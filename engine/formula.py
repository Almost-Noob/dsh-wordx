"""Formula support for the Word Forge engine (LaTeX / MathML / OMML -> OMML).

Create and edit commands describe a formula with a spec object holding exactly
one of three sources::

    {"latex": "\\frac{-b\\pm\\sqrt{b^2-4ac}}{2a}"}
    {"mathml": "<math xmlns=...><mfrac>...</mfrac></math>"}
    {"omml": "<m:oMath xmlns:m=...>...</m:oMath>"}

``build_omml`` normalises all three into an lxml ``<m:oMath>`` element that
``create.py`` / ``edit.py`` append to a ``w:p``.  The LaTeX converter covers
the subset documented in ``_SUPPORTED_HELP`` and raises ``EngineError`` with
``code='UNSUPPORTED_LATEX'`` for anything it does not understand, instead of
producing broken math.  MathML is converted through the official
``MML2OMML.XSL`` stylesheet that ships with Microsoft Office; raw OMML is
validated and passed through.

Only the standard library, ``lxml`` and ``common`` are required.
"""

from __future__ import annotations

import copy
import os
import re
from pathlib import Path
from typing import Any, Iterable

from lxml import etree

from common import EngineError, M_NS, W_NS

#: MathML 3 namespace, the input language of MML2OMML.XSL.
MATHML_NS = "http://www.w3.org/1998/Math/MathML"
#: XML namespace used for ``xml:space="preserve"`` on ``m:t``.
XML_NS = "http://www.w3.org/XML/1998/namespace"

__all__ = [
    "build_omml",
    "latex_to_omml",
    "mathml_to_omml",
    "omml_from_xml",
    "wrap_math_paragraph",
    "find_mml2omml_xsl",
]


# ---------------------------------------------------------------------------
# OMML helpers
# ---------------------------------------------------------------------------

_M = "{%s}" % M_NS
_W = "{%s}" % W_NS
_XML_SPACE = "{%s}space" % XML_NS
_W_RPR = _W + "rPr"
_W_RFONTS = _W + "rFonts"
_W_EAST_ASIA = _W + "eastAsia"

#: East Asian face used for CJK glyphs inside math runs (Cambria Math lacks
#: CJK coverage and Word's fallback misses some characters).
_CJK_FONT = "宋体"


def _m(tag: str) -> str:
    """Return the Clark notation tag for an OMML element."""
    return _M + tag


def _mval() -> str:
    return _m("val")


def _new(tag: str, parent=None):
    """Create an ``m:`` element, optionally appending it to ``parent``."""
    node = etree.Element(_m(tag))
    if parent is not None:
        parent.append(node)
    return node


def _add_argument(parent, tag: str, children: Iterable | None):
    """Append a ``m:e`` / ``m:num`` style argument container."""
    node = etree.SubElement(parent, _m(tag))
    for child in children or ():
        node.append(child)
    return node


def _math_run(text: str, *, style: str | None = None):
    """Build ``<m:r>`` with an optional ``m:sty`` (p/b/i/bi) and xml:space.

    Runs that contain CJK characters also get an explicit East Asian font in
    ``w:rPr``.  Word's math font (Cambria Math) has no CJK coverage and its
    automatic fallback is unreliable (some glyphs render as missing-glyph
    boxes), so pinning the East Asian face keeps ``\\text{中文}`` readable.
    """
    run = _new("r")
    if style:
        rpr = etree.SubElement(run, _m("rPr"))
        sty = etree.SubElement(rpr, _m("sty"))
        sty.set(_mval(), style)
    if any(_is_cjk(char) for char in text):
        word_rpr = etree.SubElement(run, _W_RPR)
        fonts = etree.SubElement(word_rpr, _W_RFONTS)
        fonts.set(_W_EAST_ASIA, _CJK_FONT)
    t = etree.SubElement(run, _m("t"))
    t.text = text
    if text and (" " in text or text[:1].isspace() or text[-1:].isspace()):
        t.set(_XML_SPACE, "preserve")
    return run


def _upright_run(text: str):
    """A non-italic (plain text / operator / digit / CJK) run."""
    return _math_run(text, style="p")


def _variable_run(text: str):
    """A math run with Word's default (italic) variable style."""
    return _math_run(text)


def _fraction(numerator, denominator):
    node = _new("f")
    fpr = etree.SubElement(node, _m("fPr"))
    kind = etree.SubElement(fpr, _m("type"))
    kind.set(_mval(), "bar")
    _add_argument(node, "num", numerator)
    _add_argument(node, "den", denominator)
    return node


def _radical(degree, body):
    node = _new("rad")
    if degree:
        # A degree removes degHide; Word then shows the index in the corner.
        _add_argument(node, "deg", degree)
    else:
        radpr = etree.SubElement(node, _m("radPr"))
        deg_hide = etree.SubElement(radpr, _m("degHide"))
        deg_hide.set(_mval(), "1")
        _add_argument(node, "deg", ())
    _add_argument(node, "e", body)
    return node


def _script(base, sub, sup):
    """Build m:sSup / m:sSub / m:sSubSup; child order is e, sub, sup."""
    if sub is not None and sup is not None:
        node = _new("sSubSup")
        _add_argument(node, "e", base)
        _add_argument(node, "sub", sub)
        _add_argument(node, "sup", sup)
    elif sub is not None:
        node = _new("sSub")
        _add_argument(node, "e", base)
        _add_argument(node, "sub", sub)
    else:
        node = _new("sSup")
        _add_argument(node, "e", base)
        _add_argument(node, "sup", sup)
    return node


def _nary(chr_value: str, limit_location: str, sub, sup, body):
    """Build an n-ary operator; schema order is naryPr, sub, sup, e."""
    node = _new("nary")
    npr = etree.SubElement(node, _m("naryPr"))
    char = etree.SubElement(npr, _m("chr"))
    char.set(_mval(), chr_value)
    limit = etree.SubElement(npr, _m("limLoc"))
    limit.set(_mval(), limit_location)
    if not sub:
        hide_sub = etree.SubElement(npr, _m("subHide"))
        hide_sub.set(_mval(), "1")
    if not sup:
        hide_sup = etree.SubElement(npr, _m("supHide"))
        hide_sup.set(_mval(), "1")
    _add_argument(node, "sub", sub or ())
    _add_argument(node, "sup", sup or ())
    _add_argument(node, "e", body or ())
    return node


def _delimited(begin: str, end: str, body):
    """Build an ``m:d`` delimiter; body goes inside a single ``m:e``."""
    node = _new("d")
    dpr = etree.SubElement(node, _m("dPr"))
    beg = etree.SubElement(dpr, _m("begChr"))
    beg.set(_mval(), begin)
    finish = etree.SubElement(dpr, _m("endChr"))
    finish.set(_mval(), end)
    grow = etree.SubElement(dpr, _m("grow"))
    grow.set(_mval(), "1")
    _add_argument(node, "e", body)
    return node


def _accent(chr_value: str, body):
    node = _new("acc")
    apr = etree.SubElement(node, _m("accPr"))
    char = etree.SubElement(apr, _m("chr"))
    char.set(_mval(), chr_value)
    _add_argument(node, "e", body)
    return node


def _overbar(body):
    node = _new("bar")
    bpr = etree.SubElement(node, _m("barPr"))
    pos = etree.SubElement(bpr, _m("pos"))
    pos.set(_mval(), "top")
    _add_argument(node, "e", body)
    return node


def _limit_low(name_run, limit):
    """Build ``m:limLow`` used for ``\\lim_{...}``; order is e, lim."""
    node = _new("limLow")
    _add_argument(node, "e", name_run)
    _add_argument(node, "lim", limit)
    return node


def _matrix(rows, *, left_aligned: bool = False):
    """Build ``m:m`` from a list of rows, each a list of cell element lists."""
    matrix = _new("m")
    columns = max((len(row) for row in rows), default=1) or 1
    if left_aligned:
        mpr = etree.SubElement(matrix, _m("mPr"))
        mcs = etree.SubElement(mpr, _m("mcs"))
        mc = etree.SubElement(mcs, _m("mc"))
        mcpr = etree.SubElement(mc, _m("mcPr"))
        count = etree.SubElement(mcpr, _m("count"))
        count.set(_mval(), str(columns))
        jc = etree.SubElement(mcpr, _m("mcJc"))
        jc.set(_mval(), "left")
    for row in rows:
        row_element = etree.SubElement(matrix, _m("mr"))
        padded = list(row) + [[] for _ in range(columns - len(row))]
        for cell in padded:
            _add_argument(row_element, "e", cell)
    return matrix


def _style_elements(elements, style: str):
    """Force an ``m:sty`` value on every ``m:r`` inside ``elements``."""
    for element in elements:
        for run in element.iter(_m("r")):
            rpr = run.find(_m("rPr"))
            if rpr is None:
                rpr = etree.Element(_m("rPr"))
                run.insert(0, rpr)
            sty = rpr.find(_m("sty"))
            if sty is None:
                sty = etree.SubElement(rpr, _m("sty"))
            sty.set(_mval(), style)
    return elements


def _new_document_root():
    """A standalone ``<m:oMath>`` root with the ``m`` prefix declared."""
    return etree.Element(_m("oMath"), nsmap={"m": M_NS})


# ---------------------------------------------------------------------------
# MML2OMML.XSL discovery
# ---------------------------------------------------------------------------

_XSL_CACHE: dict[str, etree.XSLT] = {}


def _candidate_xsl_paths() -> Iterable[Path]:
    override = os.environ.get("WORDX_MML2OMML")
    if override and override.strip():
        yield Path(override.strip())
    office_roots: list[Path] = []
    for variable in ("ProgramFiles", "ProgramW6432", "ProgramFiles(x86)"):
        value = os.environ.get(variable)
        if value:
            office_roots.append(Path(value) / "Microsoft Office")
    office_roots.extend(
        [
            Path(r"C:\Program Files\Microsoft Office"),
            Path(r"C:\Program Files (x86)\Microsoft Office"),
        ]
    )
    seen: set[str] = set()
    for root in office_roots:
        key = str(root).lower()
        if key in seen:
            continue
        seen.add(key)
        for subdir in (
            "root/Office16",
            "root/Office15",
            "root/Office14",
            "Office16",
            "Office15",
            "Office14",
        ):
            yield root / subdir / "MML2OMML.XSL"


def find_mml2omml_xsl() -> Path | None:
    """Return the first existing MML2OMML.XSL, honouring WORDX_MML2OMML."""
    for candidate in _candidate_xsl_paths():
        try:
            if candidate.is_file():
                return candidate
        except OSError:
            continue
    return None


def _load_stylesheet(path: Path) -> etree.XSLT:
    key = str(path)
    cached = _XSL_CACHE.get(key)
    if cached is not None:
        return cached
    try:
        transform = etree.XSLT(etree.parse(str(path)))
    except (OSError, etree.XMLSyntaxError, etree.XSLTParseError) as error:
        raise EngineError(
            f"cannot load MathML stylesheet {path}: {error}",
            "MATHML_UNAVAILABLE",
            hint="set WORDX_MML2OMML to a valid MML2OMML.XSL, or use a 'latex' / 'omml' formula source",
        )
    _XSL_CACHE[key] = transform
    return transform


# ---------------------------------------------------------------------------
# OMML builders used by the LaTeX parser (fractions, roots, accents, ...)
# ---------------------------------------------------------------------------

_FRACTION_COMMANDS = {"frac", "dfrac", "tfrac", "cfrac"}

_ACCENT_COMMANDS = {
    "hat": "\u0302",
    "widehat": "\u0302",
    "tilde": "\u0303",
    "widetilde": "\u0303",
    "dot": "\u0307",
    "ddot": "\u0308",
    "dddot": "\u20db",
    "acute": "\u0301",
    "grave": "\u0300",
    "check": "\u030c",
    "breve": "\u0306",
    "bar": "\u00af",
    "vec": "\u20d7",
    "overrightarrow": "\u20d7",
}

_TEXT_COMMANDS = {
    "text": "p",
    "textrm": "p",
    "textup": "p",
    "textnormal": "p",
    "mbox": "p",
    "textbf": "b",
    "textit": "i",
}

_STYLE_COMMANDS = {
    "mathrm": "p",
    "mathbf": "b",
    "mathit": "i",
    "mathbb": "p",
    "mathcal": "p",
    "mathfrak": "p",
    "mathsf": "p",
    "mathtt": "p",
    "boldsymbol": "bi",
    "bm": "bi",
    "operatorname": "p",
}

_IGNORED_COMMANDS = {
    # Sizing / layout hints with no OMML equivalent.
    "displaystyle",
    "textstyle",
    "scriptstyle",
    "scriptscriptstyle",
    "limits",
    "nolimits",
    "quad",
    "qquad",
    "enspace",
    "thinspace",
    "medspace",
    "thickspace",
    "negthinspace",
    "negmedspace",
    "negthickspace",
    "allowbreak",
    "nobreak",
    "relax",
    "nonumber",
    "notag",
}

#: Commands ignored when they appear between an atom and its scripts.
_IGNORED_ATOM_COMMANDS = {
    "displaystyle",
    "textstyle",
    "scriptstyle",
    "scriptscriptstyle",
    "limits",
    "nolimits",
}

_FUNCTION_COMMANDS = {
    "sin",
    "cos",
    "tan",
    "cot",
    "sec",
    "csc",
    "arcsin",
    "arccos",
    "arctan",
    "sinh",
    "cosh",
    "tanh",
    "coth",
    "log",
    "ln",
    "lg",
    "exp",
    "max",
    "min",
    "det",
    "gcd",
    "deg",
    "dim",
    "hom",
    "ker",
    "arg",
    "sup",
    "inf",
    "limsup",
    "liminf",
}

#: N-ary operators: command -> (character, limit location).
_NARY_COMMANDS = {
    "sum": ("\u2211", "undOvr"),
    "prod": ("\u220f", "undOvr"),
    "coprod": ("\u2210", "undOvr"),
    "bigcup": ("\u22c3", "undOvr"),
    "bigcap": ("\u22c2", "undOvr"),
    "bigvee": ("\u22c1", "undOvr"),
    "bigwedge": ("\u22c0", "undOvr"),
    "int": ("\u222b", "subSup"),
    "iint": ("\u222c", "subSup"),
    "iiint": ("\u222d", "subSup"),
    "oint": ("\u222e", "subSup"),
}

#: Greek letters keep Word's default math italic.
_GREEK_COMMANDS = {
    "alpha": "\u03b1",
    "beta": "\u03b2",
    "gamma": "\u03b3",
    "delta": "\u03b4",
    "epsilon": "\u03f5",
    "varepsilon": "\u03b5",
    "zeta": "\u03b6",
    "eta": "\u03b7",
    "theta": "\u03b8",
    "vartheta": "\u03d1",
    "iota": "\u03b9",
    "kappa": "\u03ba",
    "varkappa": "\u03f0",
    "lambda": "\u03bb",
    "mu": "\u03bc",
    "nu": "\u03bd",
    "xi": "\u03be",
    "omicron": "\u03bf",
    "pi": "\u03c0",
    "varpi": "\u03d6",
    "rho": "\u03c1",
    "varrho": "\u03f1",
    "sigma": "\u03c3",
    "varsigma": "\u03c2",
    "tau": "\u03c4",
    "upsilon": "\u03c5",
    "phi": "\u03d5",
    "varphi": "\u03c6",
    "chi": "\u03c7",
    "psi": "\u03c8",
    "omega": "\u03c9",
    "Gamma": "\u0393",
    "Delta": "\u0394",
    "Theta": "\u0398",
    "Lambda": "\u039b",
    "Xi": "\u039e",
    "Pi": "\u03a0",
    "Sigma": "\u03a3",
    "Upsilon": "\u03a5",
    "Phi": "\u03a6",
    "Psi": "\u03a8",
    "Omega": "\u03a9",
    "varGamma": "\u0393",
    "varDelta": "\u0394",
    "varTheta": "\u0398",
    "varLambda": "\u039b",
    "varXi": "\u039e",
    "varPi": "\u03a0",
    "varSigma": "\u03a3",
    "varUpsilon": "\u03a5",
    "varPhi": "\u03a6",
    "varPsi": "\u03a8",
    "varOmega": "\u03a9",
}

#: Symbols rendered upright (relations, operators, punctuation).
_SYMBOL_COMMANDS = {
    "pm": "\u00b1",
    "mp": "\u2213",
    "times": "\u00d7",
    "div": "\u00f7",
    "cdot": "\u22c5",
    "ast": "\u2217",
    "star": "\u22c6",
    "circ": "\u2218",
    "bullet": "\u2219",
    "leq": "\u2264",
    "le": "\u2264",
    "geq": "\u2265",
    "ge": "\u2265",
    "neq": "\u2260",
    "ne": "\u2260",
    "approx": "\u2248",
    "equiv": "\u2261",
    "sim": "\u223c",
    "simeq": "\u2243",
    "cong": "\u2245",
    "propto": "\u221d",
    "ll": "\u226a",
    "gg": "\u226b",
    "to": "\u2192",
    "rightarrow": "\u2192",
    "leftarrow": "\u2190",
    "Rightarrow": "\u21d2",
    "Leftarrow": "\u21d0",
    "leftrightarrow": "\u2194",
    "Leftrightarrow": "\u21d4",
    "mapsto": "\u21a6",
    "infty": "\u221e",
    "in": "\u2208",
    "notin": "\u2209",
    "ni": "\u220b",
    "subset": "\u2282",
    "subseteq": "\u2286",
    "supset": "\u2283",
    "supseteq": "\u2287",
    "cup": "\u222a",
    "cap": "\u2229",
    "setminus": "\u2216",
    "emptyset": "\u2205",
    "varnothing": "\u2205",
    "forall": "\u2200",
    "exists": "\u2203",
    "nexists": "\u2204",
    "angle": "\u2220",
    "perp": "\u22a5",
    "parallel": "\u2225",
    "mid": "\u2223",
    "ldots": "\u2026",
    "dots": "\u2026",
    "cdots": "\u22ef",
    "vdots": "\u22ee",
    "ddots": "\u22f1",
    "prime": "\u2032",
    "therefore": "\u2234",
    "because": "\u2235",
    "degree": "\u00b0",
    "langle": "\u27e8",
    "rangle": "\u27e9",
    "lfloor": "\u230a",
    "rfloor": "\u230b",
    "lceil": "\u2308",
    "rceil": "\u2309",
    "vert": "|",
    "lvert": "|",
    "rvert": "|",
    "Vert": "\u2016",
    "lVert": "\u2016",
    "rVert": "\u2016",
    "backslash": "\\",
    "lbrace": "{",
    "rbrace": "}",
    "lbrack": "[",
    "rbrack": "]",
}

#: Symbols that Word treats as italic variables rather than upright operators.
_VARIABLE_SYMBOLS = {
    "partial": "\u2202",
    "nabla": "\u2207",
    "ell": "\u2113",
}

#: Single-char punctuation / operator atoms rendered upright.
_LITERAL_OPERATORS = {
    "-": "\u2212",
    "+": "+",
    "=": "=",
    "<": "<",
    ">": ">",
    "/": "/",
    "(": "(",
    ")": ")",
    "[": "[",
    "]": "]",
    "|": "|",
    ",": ",",
    ".": ".",
    ":": ":",
    ";": ";",
    "!": "!",
    "?": "?",
    "'": "\u2032",
    "*": "\u2217",
    "%": "%",
    "#": "#",
    "$": "$",
    "@": "@",
    "`": "`",
    '"': '"',
}

#: Escaped LaTeX punctuation: command -> literal character.
_ESCAPED_CHARACTERS = {
    "{": "{",
    "}": "}",
    "|": "\u2016",
    "%": "%",
    "&": "&",
    "_": "_",
    "#": "#",
    "$": "$",
}

#: Environments mapped to delimiter pairs; ``None`` means no delimiter.
_ENVIRONMENTS = {
    "matrix": (None, None),
    "pmatrix": ("(", ")"),
    "bmatrix": ("[", "]"),
    "Bmatrix": ("{", "}"),
    "vmatrix": ("|", "|"),
    "Vmatrix": ("\u2016", "\u2016"),
    "cases": ("{", ""),
}

#: Delimiters accepted by \left / \right.
_DELIMITER_COMMANDS = {
    "\\": "",  # not used
    "{": "{",
    "}": "}",
    "|": "\u2016",
    "vert": "|",
    "lvert": "|",
    "rvert": "|",
    "Vert": "\u2016",
    "lVert": "\u2016",
    "rVert": "\u2016",
    "langle": "\u27e8",
    "rangle": "\u27e9",
    "lfloor": "\u230a",
    "rfloor": "\u230b",
    "lceil": "\u2308",
    "rceil": "\u2309",
    "backslash": "\\",
    "lbrace": "{",
    "rbrace": "}",
    "lbrack": "[",
    "rbrack": "]",
}

_DELIMITER_CHARACTERS = set("()[]{}|/<>.")

_SUPPORTED_HELP = (
    "fractions (\\frac, \\dfrac, \\tfrac), roots (\\sqrt, \\sqrt[n]), "
    "scripts (^, _), n-ary operators (\\sum, \\prod, \\int, \\oint, \\lim), "
    "functions (\\sin, \\log, ...), delimiters (\\left...\\right), "
    "text (\\text, \\mathrm, \\mathbf, \\mathit), accents "
    "(\\overline, \\bar, \\vec, \\hat, \\dot, \\ddot, \\tilde), matrices "
    "(matrix/pmatrix/bmatrix/vmatrix and cases) and Greek letters / common "
    "symbols"
)

_MAX_NESTING = 128


class _LatexParser:
    """Recursive-descent parser turning a LaTeX subset into OMML elements."""

    def __init__(self, latex: str):
        self.latex = latex
        self.length = len(latex)
        self.pos = 0
        self.depth = 0

    # -- small scanning helpers -------------------------------------------

    def _skip_whitespace(self) -> None:
        while self.pos < self.length and self.latex[self.pos].isspace():
            self.pos += 1

    def _peek(self) -> str:
        return self.latex[self.pos] if self.pos < self.length else ""

    def _error(
        self,
        message: str,
        code: str = "BAD_LATEX",
        hint: str | None = None,
    ) -> EngineError:
        return EngineError(
            f"{message} (LaTeX position {self.pos})", code, hint=hint
        )

    def _peek_command_name(self) -> str | None:
        if self.pos >= self.length or self.latex[self.pos] != "\\":
            return None
        index = self.pos + 1
        if index >= self.length:
            return None
        char = self.latex[index]
        if char.isascii() and char.isalpha():
            while (
                index < self.length
                and self.latex[index].isascii()
                and self.latex[index].isalpha()
            ):
                index += 1
            return self.latex[self.pos + 1:index]
        return char

    def _read_command(self) -> str:
        """Consume a backslash command and return its name (single char or word)."""
        if self.pos >= self.length or self.latex[self.pos] != "\\":
            raise self._error("expected a LaTeX command")
        self.pos += 1
        if self.pos >= self.length:
            raise self._error("dangling backslash at end of formula")
        char = self.latex[self.pos]
        if char.isascii() and char.isalpha():
            start = self.pos
            while (
                self.pos < self.length
                and self.latex[self.pos].isascii()
                and self.latex[self.pos].isalpha()
            ):
                self.pos += 1
            return self.latex[start:self.pos]
        self.pos += 1
        return char

    def _enter(self) -> None:
        self.depth += 1
        if self.depth > _MAX_NESTING:
            raise self._error("formula is nested too deeply")

    def _leave(self) -> None:
        self.depth -= 1

    # -- sequence / item --------------------------------------------------

    def parse(self) -> list:
        elements = self._parse_sequence(frozenset())
        if self.pos < self.length:
            raise self._error("unexpected trailing input")
        return elements

    def _at_stop(self, stops: frozenset) -> bool:
        if not stops or self.pos >= self.length:
            return False
        char = self.latex[self.pos]
        if char in stops:
            return True
        if char == "\\":
            name = self._peek_command_name()
            if name == "\\" and "row" in stops:
                return True
            if name == "right" and "right" in stops:
                return True
            if name == "end" and "end" in stops:
                return True
        return False

    def _parse_sequence(self, stops: frozenset) -> list:
        elements: list = []
        while True:
            self._skip_whitespace()
            if self.pos >= self.length:
                break
            if self._at_stop(stops):
                break
            elements.extend(self._parse_item(stops))
        return elements

    def _parse_item(self, stops: frozenset) -> list:
        self._enter()
        try:
            elements, meta = self._parse_atom(stops)
            sub = None
            sup = None
            while True:
                self._skip_whitespace()
                if self.pos >= self.length:
                    break
                if self.latex[self.pos] == "\\":
                    name = self._peek_command_name()
                    if name in _IGNORED_ATOM_COMMANDS:
                        self._read_command()
                        continue
                char = self.latex[self.pos]
                if char == "^":
                    if sup is not None:
                        raise self._error("multiple superscripts on one base")
                    self.pos += 1
                    sup = self._parse_script_argument("superscript")
                elif char == "_":
                    if sub is not None:
                        raise self._error("multiple subscripts on one base")
                    self.pos += 1
                    sub = self._parse_script_argument("subscript")
                else:
                    break
            if sub is not None and not sub:
                sub = None
            if sup is not None and not sup:
                sup = None
            if meta.get("nary") is not None:
                body = self._parse_operand(stops)
                return [_nary(meta["nary"][0], meta["nary"][1], sub, sup, body)]
            if meta.get("lim"):
                result = self._build_lim_item(elements, sub, sup)
                if self._starts_function_argument():
                    result.append(_math_run("\u2009", style="p"))
                return result
            if meta.get("func"):
                if sub is not None or sup is not None:
                    result = [_script(elements, sub, sup)]
                else:
                    result = list(elements)
                if self._starts_function_argument():
                    result.append(_math_run("\u2009", style="p"))
                return result
            if sub is None and sup is None:
                return elements
            if meta.get("group"):
                base = list(elements)
                prefix: list = []
            else:
                base = list(elements[-1:])
                prefix = list(elements[:-1])
            return prefix + [_script(base, sub, sup)]
        finally:
            self._leave()

    def _starts_function_argument(self) -> bool:
        """Whether the next token should be separated from a function name.

        Word has no automatic spacing between a plain-text run such as
        ``sin`` and a following variable, so a thin space is emitted after
        function names when an argument-like token follows (``\\sin x`` but
        not ``\\sin(x)``).
        """
        index = self.pos
        while index < self.length and self.latex[index].isspace():
            index += 1
        if index >= self.length:
            return False
        char = self.latex[index]
        if char == "\\":
            name = self._peek_command_name()
            if name is None:
                return False
            if name in {"right", "end", "\\", "left"}:
                return False
            if name in _IGNORED_COMMANDS or name in {" ", ",", ";", ":", "!"}:
                return False
            if name in _ESCAPED_CHARACTERS:
                return False
            return True
        if char in _LITERAL_OPERATORS:
            return False
        if char in "~^_":
            return False
        if char == "&":
            return False
        return True

    def _parse_operand(self, stops: frozenset) -> list:
        """Parse the single item following an n-ary operator (its m:e body)."""
        self._skip_whitespace()
        if self.pos >= self.length or self._at_stop(stops):
            return []
        if self.latex[self.pos] in "^_":
            return []
        return self._parse_item(stops)

    def _parse_script_argument(self, kind: str) -> list:
        self._skip_whitespace()
        if self.pos >= self.length:
            raise self._error(f"missing {kind} after script marker")
        char = self.latex[self.pos]
        if char == "}":
            raise self._error(f"missing {kind} before '}}'")
        if char in "^_":
            raise self._error(f"missing {kind} after script marker")
        if char == "{":
            self.pos += 1
            self._enter()
            try:
                elements = self._parse_sequence(frozenset({"}"}))
            finally:
                self._leave()
            if self.pos >= self.length or self.latex[self.pos] != "}":
                raise self._error(f"unclosed '{{' in {kind}")
            self.pos += 1
            return elements
        elements, meta = self._parse_atom(frozenset())
        return self._materialize(elements, meta)

    def _materialize(self, elements: list, meta: dict) -> list:
        if meta.get("nary") is not None:
            return [_nary(meta["nary"][0], meta["nary"][1], None, None, [])]
        return elements

    def _build_lim_item(self, elements: list, sub, sup) -> list:
        if sub is not None and sup is None:
            return [_limit_low(elements, sub)]
        if sub is not None and sup is not None:
            return [_script(elements, sub, sup)]
        if sup is not None:
            return [_script(elements, None, sup)]
        return elements

    # -- atoms ------------------------------------------------------------

    def _parse_atom(self, stops: frozenset):
        self._skip_whitespace()
        if self.pos >= self.length:
            return [], {}
        char = self.latex[self.pos]

        if char == "{":
            self.pos += 1
            self._enter()
            try:
                elements = self._parse_sequence(frozenset({"}"}))
            finally:
                self._leave()
            if self.pos >= self.length or self.latex[self.pos] != "}":
                raise self._error("unclosed '{' group")
            self.pos += 1
            return elements, {"group": True}
        if char == "}":
            raise self._error("unexpected closing '}'")
        if char in "^_":
            raise self._error(f"'{char}' has no base expression")
        if char == "&":
            raise self._error("misplaced alignment tab '&' outside an environment")
        if char == "\\":
            return self._parse_command_atom()
        if char == "~":
            # LaTeX non-breaking space: math spacing is handled by Word.
            self.pos += 1
            return [], {}
        if char.isascii() and char.isalpha():
            start = self.pos
            while (
                self.pos < self.length
                and self.latex[self.pos].isascii()
                and self.latex[self.pos].isalpha()
            ):
                self.pos += 1
            return self._split_last_for_script(self.latex[start:self.pos], None), {}
        if char.isdigit() or (
            char == "." and self.pos + 1 < self.length and self.latex[self.pos + 1].isdigit()
        ):
            start = self.pos
            while self.pos < self.length and (
                self.latex[self.pos].isdigit() or self.latex[self.pos] == "."
            ):
                self.pos += 1
            return self._split_last_for_script(self.latex[start:self.pos], "p"), {}
        if char.isascii():
            self.pos += 1
            literal = _LITERAL_OPERATORS.get(char, char)
            return [_math_run(literal, style="p")], {}
        return self._parse_unicode_text()

    def _parse_unicode_text(self):
        """CJK / full-width / symbol characters: upright text, coalesced."""
        start = self.pos
        first = self.latex[start]
        variable = first.isalpha() and not _is_cjk(first)
        while self.pos < self.length:
            char = self.latex[self.pos]
            if char in "\\{}^_&" or char.isspace() or char.isascii():
                break
            if variable:
                if not (char.isalpha() and not _is_cjk(char)):
                    break
            else:
                if char.isalpha() and not _is_cjk(char):
                    break
            self.pos += 1
        if self.pos == start:  # defensive: always make progress
            self.pos += 1
        raw = self.latex[start:self.pos]
        if variable:
            return self._split_last_for_script(raw, None), {}
        return self._split_last_for_script(raw, "p"), {}

    def _split_last_for_script(self, raw: str, style: str | None):
        """Split the last character off when it carries a following script.

        ``ab^2`` applies the exponent to ``b`` only (TeX semantics), so the run
        holding the last character must be a separate element.
        """
        if len(raw) > 1 and self._next_significant_char() in ("^", "_"):
            return [
                _math_run(raw[:-1], style=style),
                _math_run(raw[-1], style=style),
            ]
        return [_math_run(raw, style=style)]

    def _next_significant_char(self) -> str:
        index = self.pos
        while index < self.length and self.latex[index].isspace():
            index += 1
        return self.latex[index] if index < self.length else ""

    # -- commands ---------------------------------------------------------

    def _parse_command_atom(self):
        name = self._read_command()

        if name in _FRACTION_COMMANDS:
            return [self._build_fraction(name)], {}
        if name == "sqrt":
            return [self._build_sqrt()], {}
        if name == "left":
            return [self._build_left_right()], {}
        if name == "right":
            raise self._error("\\right without a matching \\left")
        if name == "begin":
            return self._parse_environment(), {}
        if name == "end":
            raise self._error("unexpected \\end without an open environment")
        if name in _TEXT_COMMANDS:
            return self._build_text(name), {}
        if name in _STYLE_COMMANDS:
            return self._build_styled(name), {}
        if name in _ACCENT_COMMANDS:
            return [self._build_accent(name)], {}
        if name == "overline":
            return [self._build_overline()], {}
        if name in _IGNORED_COMMANDS:
            return [], {}
        if name == "lim":
            return [_upright_run("lim")], {"lim": True}
        if name in _NARY_COMMANDS:
            return [], {"nary": _NARY_COMMANDS[name]}
        if name in _FUNCTION_COMMANDS:
            return [_upright_run(name)], {"func": True}
        if name in _GREEK_COMMANDS:
            return [_variable_run(_GREEK_COMMANDS[name])], {}
        if name in _SYMBOL_COMMANDS:
            return [_upright_run(_SYMBOL_COMMANDS[name])], {}
        if name in _VARIABLE_SYMBOLS:
            return [_variable_run(_VARIABLE_SYMBOLS[name])], {}
        if name in _ESCAPED_CHARACTERS:
            return [_upright_run(_ESCAPED_CHARACTERS[name])], {}
        # Spacing commands (\quad, \, ...) are no-ops in OMML.
        if name in {" ", ",", ";", ":", "!"}:
            return [], {}
        if name == "\\":
            # A stray line break outside an environment: ignore it.
            return [], {}
        raise self._error(
            f"unsupported LaTeX command \\{name}",
            "UNSUPPORTED_LATEX",
            hint="supported constructs: " + _SUPPORTED_HELP,
        )

    # -- argument parsing --------------------------------------------------

    def _parse_argument(self, command: str, role: str):
        self._skip_whitespace()
        if self.pos >= self.length:
            raise self._error(f"missing {role} for \\{command}")
        char = self.latex[self.pos]
        if char == "}":
            raise self._error(f"missing {role} for \\{command} before '}}'")
        if char in "^_":
            raise self._error(f"missing {role} for \\{command}")
        if char == "{":
            self.pos += 1
            self._enter()
            try:
                elements = self._parse_sequence(frozenset({"}"}))
            finally:
                self._leave()
            if self.pos >= self.length or self.latex[self.pos] != "}":
                raise self._error(f"unclosed '{{' in \\{command} {role}")
            self.pos += 1
            return elements
        elements, meta = self._parse_atom(frozenset())
        return self._materialize(elements, meta)

    def _read_braced_name(self, command: str, what: str) -> str:
        self._skip_whitespace()
        if self.pos >= self.length or self.latex[self.pos] != "{":
            raise self._error(f"expected a braced {what} after \\{command}")
        close = self.latex.find("}", self.pos + 1)
        if close < 0:
            raise self._error(f"unclosed {what} after \\{command}")
        value = self.latex[self.pos + 1:close].strip()
        self.pos = close + 1
        if not value:
            raise self._error(f"empty {what} after \\{command}")
        return value

    # -- builders ----------------------------------------------------------

    def _build_fraction(self, command: str):
        numerator = self._parse_argument(command, "numerator")
        denominator = self._parse_argument(command, "denominator")
        return _fraction(numerator, denominator)

    def _build_sqrt(self):
        self._skip_whitespace()
        degree: list = []
        if self._peek() == "[":
            self.pos += 1
            self._enter()
            try:
                degree = self._parse_sequence(frozenset({"]"}))
            finally:
                self._leave()
            if self.pos >= self.length or self.latex[self.pos] != "]":
                raise self._error("unclosed '[' in \\sqrt degree")
            self.pos += 1
        body = self._parse_argument("sqrt", "radicand")
        return _radical(degree, body)

    def _build_text(self, command: str):
        text = self._read_verbatim_group(command)
        text = re.sub(r"\s+", " ", text)
        if not text:
            return []
        return [_math_run(text, style=_TEXT_COMMANDS[command])]

    def _build_styled(self, command: str):
        elements = self._parse_argument(command, "argument")
        return _style_elements(elements, _STYLE_COMMANDS[command])

    def _build_accent(self, command: str):
        body = self._parse_argument(command, "argument")
        return _accent(_ACCENT_COMMANDS[command], body)

    def _build_overline(self):
        body = self._parse_argument("overline", "argument")
        return _overbar(body)

    def _read_verbatim_group(self, command: str) -> str:
        self._skip_whitespace()
        if self.pos >= self.length or self.latex[self.pos] != "{":
            raise self._error(f"expected '{{...}}' after \\{command}")
        self.pos += 1
        chars: list[str] = []
        depth = 1
        while self.pos < self.length:
            char = self.latex[self.pos]
            if char == "\\" and self.pos + 1 < self.length:
                nxt = self.latex[self.pos + 1]
                if nxt in "{}%&_$#\\":
                    if nxt == "\\":
                        chars.append(" ")
                    else:
                        chars.append(nxt)
                    self.pos += 2
                    continue
                chars.append("\\")
                self.pos += 1
                continue
            if char == "{":
                depth += 1
                chars.append(char)
                self.pos += 1
                continue
            if char == "}":
                depth -= 1
                self.pos += 1
                if depth == 0:
                    return "".join(chars)
                chars.append(char)
                continue
            chars.append(char)
            self.pos += 1
        raise self._error(f"unclosed '{{' in \\{command}")

    def _parse_delimiter(self, command: str) -> str:
        self._skip_whitespace()
        if self.pos >= self.length:
            raise self._error(f"missing delimiter after \\{command}")
        char = self.latex[self.pos]
        if char == "\\":
            name = self._read_command()
            if name in _DELIMITER_COMMANDS:
                return _DELIMITER_COMMANDS[name]
            raise self._error(f"unsupported delimiter \\{name} after \\{command}")
        if char == ".":
            self.pos += 1
            return ""
        if char in _DELIMITER_CHARACTERS:
            self.pos += 1
            return char
        raise self._error(f"expected a delimiter after \\{command}")

    def _build_left_right(self):
        begin = self._parse_delimiter("left")
        body = self._parse_sequence(frozenset({"right"}))
        if self._peek_command_name() != "right":
            raise self._error("\\left without a matching \\right")
        self._read_command()
        end = self._parse_delimiter("right")
        return _delimited(begin, end, body)

    # -- environments ------------------------------------------------------

    def _peek_environment_end(self) -> str | None:
        if self.pos >= self.length or self.latex[self.pos] != "\\":
            return None
        if self._peek_command_name() != "end":
            return None
        index = self.pos + 1 + 3
        while index < self.length and self.latex[index].isspace():
            index += 1
        if index >= self.length or self.latex[index] != "{":
            raise self._error("expected '{name}' after \\end")
        close = self.latex.find("}", index + 1)
        if close < 0:
            raise self._error("unclosed '\\end{...}'")
        return self.latex[index + 1:close].strip()

    def _consume_environment_end(self) -> None:
        self._read_command()  # \end
        self._read_braced_name("end", "environment name")

    def _at_row_break(self) -> bool:
        return (
            self.pos < self.length
            and self.latex[self.pos] == "\\"
            and self._peek_command_name() == "\\"
        )

    def _consume_row_break(self) -> None:
        self.pos += 2
        self._skip_whitespace()
        if self.pos < self.length and self.latex[self.pos] == "[":
            close = self.latex.find("]", self.pos + 1)
            if close < 0:
                raise self._error("unclosed '[...]' after line break")
            self.pos = close + 1

    def _parse_environment(self):
        name = self._read_braced_name("begin", "environment name")
        if name not in _ENVIRONMENTS:
            hint = (
                "supported environments: " + ", ".join(sorted(_ENVIRONMENTS))
                + "; align/gathered environments are not supported - split the "
                "formula into separate rows instead"
            )
            raise self._error(
                f"unsupported LaTeX environment '{name}'",
                "UNSUPPORTED_LATEX",
                hint=hint,
            )
        self._enter()
        try:
            rows = self._parse_environment_rows(name)
        finally:
            self._leave()
        left_aligned = name == "cases"
        matrix = _matrix(rows, left_aligned=left_aligned)
        begin, end = _ENVIRONMENTS[name]
        if begin is None and end is None:
            return [matrix]
        return [_delimited(begin, end, [matrix])]

    def _parse_environment_rows(self, name: str) -> list[list[list]]:
        rows: list[list[list]] = []
        cells: list[list] = []
        current: list = []
        cell_stops = frozenset({"&", "row", "end"})
        while True:
            self._skip_whitespace()
            if self.pos >= self.length:
                raise self._error(
                    f"unclosed environment '{name}'; missing \\end{{{name}}}"
                )
            end_name = self._peek_environment_end()
            if end_name is not None:
                if end_name != name:
                    raise self._error(
                        f"environment '\\begin{{{name}}}' was closed by "
                        f"'\\end{{{end_name}}}'"
                    )
                self._consume_environment_end()
                cells.append(current)
                rows.append(cells)
                break
            if self._at_row_break():
                self._consume_row_break()
                cells.append(current)
                rows.append(cells)
                cells = []
                current = []
                continue
            if self.latex[self.pos] == "&":
                self.pos += 1
                cells.append(current)
                current = []
                continue
            current.extend(self._parse_item(cell_stops))
        # A trailing "\\" would otherwise add a blank row.
        if len(rows) > 1 and all(not cell for cell in rows[-1]):
            rows.pop()
        return rows


def _is_cjk(char: str) -> bool:
    code = ord(char)
    return (
        0x2E80 <= code <= 0x9FFF  # CJK radicals, kana, CJK ideographs
        or 0xAC00 <= code <= 0xD7AF  # Hangul
        or 0xF900 <= code <= 0xFAFF  # CJK compatibility ideographs
        or 0xFE30 <= code <= 0xFE4F  # CJK compatibility forms
        or 0xFF00 <= code <= 0xFFEF  # full-width forms
        or 0x20000 <= code <= 0x2FA1F  # CJK extension planes
    )


# ---------------------------------------------------------------------------
# Public API
# ---------------------------------------------------------------------------

_SOURCE_KEYS = ("latex", "mathml", "omml")


def _normalize_source(spec: dict) -> tuple[str, str]:
    if not isinstance(spec, dict):
        raise EngineError(
            "formula spec must be an object with a 'latex', 'mathml' or 'omml' key",
            "FORMULA_SOURCE",
        )
    present = []
    for key in _SOURCE_KEYS:
        value = spec.get(key)
        if value is None:
            continue
        if not isinstance(value, str):
            raise EngineError(
                f"formula '{key}' must be a string, got {type(value).__name__}",
                "FORMULA_SOURCE",
            )
        if value.strip():
            present.append(key)
    if not present:
        raise EngineError(
            "formula spec needs exactly one non-empty source: 'latex', 'mathml' or 'omml'",
            "FORMULA_SOURCE",
            hint="for example {\"latex\": \"\\\\frac{a}{b}\"}",
        )
    if len(present) > 1:
        raise EngineError(
            "formula spec has more than one source: "
            + ", ".join(present)
            + "; use exactly one of 'latex', 'mathml' or 'omml'",
            "FORMULA_SOURCE",
        )
    key = present[0]
    return key, spec[key]


def build_omml(spec: dict) -> etree._Element:
    """Turn a formula spec into an ``<m:oMath>`` element.

    ``spec`` must contain exactly one non-empty of ``latex`` / ``mathml`` /
    ``omml``.  The returned element is detached and ready to be appended to a
    WordprocessingML paragraph.
    """
    key, value = _normalize_source(spec)
    if key == "latex":
        return latex_to_omml(value)
    if key == "mathml":
        return mathml_to_omml(value)
    return omml_from_xml(value)


def latex_to_omml(latex: str) -> etree._Element:
    """Convert a LaTeX subset into a standalone ``<m:oMath>`` element."""
    if not isinstance(latex, str):
        raise EngineError(
            f"LaTeX formula must be a string, got {type(latex).__name__}",
            "FORMULA_SOURCE",
        )
    source = latex.strip()
    if not source:
        raise EngineError(
            "LaTeX formula is empty",
            "FORMULA_SOURCE",
            hint="supply LaTeX such as \\\\frac{a}{b}",
        )
    parser = _LatexParser(source)
    try:
        elements = parser.parse()
    except RecursionError:
        raise EngineError(
            "LaTeX formula is nested too deeply", "BAD_LATEX"
        )
    except EngineError:
        raise
    except Exception as error:  # defensive: never leak an unstructured crash
        raise EngineError(
            f"failed to convert LaTeX formula: {error}", "BAD_LATEX"
        )
    root = _new_document_root()
    for element in elements:
        root.append(element)
    return root


def _qualify_mathml(element):
    """Recursively move a namespace-less MathML tree into the MathML namespace."""
    tag = etree.QName(element).localname
    qualified = etree.Element("{%s}%s" % (MATHML_NS, tag))
    if element.text:
        qualified.text = element.text
    for key, value in element.attrib.items():
        qualified.set(key, value)
    for child in element:
        if isinstance(child.tag, str):
            qualified.append(_qualify_mathml(child))
        if child.tail:
            qualified[-1].tail = child.tail
    return qualified


def _adopt_omath(root) -> etree._Element:
    """Extract the first ``m:oMath`` from an XSLT result and detach it."""
    if root is None:
        raise EngineError(
            "MathML conversion produced no result", "BAD_MATHML"
        )
    qname = etree.QName(root)
    if qname.namespace == M_NS and qname.localname == "oMath":
        return copy.deepcopy(root)
    if qname.namespace == M_NS and qname.localname == "oMathPara":
        found = root.find(_m("oMath"))
        if found is None:
            found = next(iter(root.iter(_m("oMath"))), None)
        if found is None:
            raise EngineError(
                "MathML conversion returned an empty oMathPara", "BAD_MATHML"
            )
        return copy.deepcopy(found)
    found = next(iter(root.iter(_m("oMath"))), None)
    if found is not None:
        return copy.deepcopy(found)
    raise EngineError(
        "MathML conversion did not produce OMML",
        "BAD_MATHML",
        hint="the stylesheet may not recognise this MathML; try a 'latex' source",
    )


def mathml_to_omml(mathml: str) -> etree._Element:
    """Convert MathML into OMML through Microsoft Office's MML2OMML.XSL."""
    if not isinstance(mathml, str):
        raise EngineError(
            f"MathML formula must be a string, got {type(mathml).__name__}",
            "FORMULA_SOURCE",
        )
    source = mathml.strip()
    if not source:
        raise EngineError(
            "MathML formula is empty",
            "FORMULA_SOURCE",
            hint="supply a <math> element",
        )
    stylesheet = find_mml2omml_xsl()
    if stylesheet is None:
        raise EngineError(
            "MML2OMML.XSL is not available, so MathML cannot be converted",
            "MATHML_UNAVAILABLE",
            hint=(
                "Microsoft Office's MML2OMML.XSL was not found; use a 'latex' "
                "or 'omml' formula source instead, or set WORDX_MML2OMML to its path"
            ),
        )
    transform = _load_stylesheet(stylesheet)
    try:
        try:
            tree = etree.fromstring(source)
        except ValueError:
            # Unicode strings with an XML encoding declaration are rejected by
            # lxml; retrying as UTF-8 bytes handles the common case.
            tree = etree.fromstring(source.encode("utf-8"))
    except etree.XMLSyntaxError as error:
        raise EngineError(
            f"invalid MathML XML: {error}",
            "BAD_MATHML",
            hint="the 'mathml' value must be well-formed XML",
        )
    if tree is None or not isinstance(tree.tag, str):
        raise EngineError("invalid MathML document", "BAD_MATHML")
    if etree.QName(tree).namespace is None and etree.QName(tree).localname == "math":
        tree = _qualify_mathml(tree)
    try:
        result = transform(tree)
    except (etree.XSLTApplyError, etree.XMLSyntaxError) as error:
        raise EngineError(
            f"MathML conversion failed: {error}",
            "BAD_MATHML",
            hint="check the MathML structure or use a 'latex' source",
        )
    return _adopt_omath(result.getroot())


def omml_from_xml(xml: str) -> etree._Element:
    """Validate raw OMML XML and return its ``<m:oMath>`` root."""
    if not isinstance(xml, str):
        raise EngineError(
            f"OMML must be a string, got {type(xml).__name__}", "BAD_OMML"
        )
    source = xml.strip()
    if not source:
        raise EngineError(
            "OMML formula is empty",
            "BAD_OMML",
            hint="supply an <m:oMath> element",
        )
    try:
        root = etree.fromstring(source.encode("utf-8"))
    except etree.XMLSyntaxError as error:
        raise EngineError(
            f"invalid OMML XML: {error}",
            "BAD_OMML",
            hint="the 'omml' value must be well-formed XML with an m:oMath root",
        )
    if not isinstance(root.tag, str):
        raise EngineError("invalid OMML document", "BAD_OMML")
    qname = etree.QName(root)
    if qname.namespace != M_NS or qname.localname not in ("oMath", "oMathPara"):
        raise EngineError(
            "OMML XML root must be <m:oMath> or <m:oMathPara> in the "
            f"{M_NS} namespace, got {qname.localname}",
            "BAD_OMML",
            hint="declare xmlns:m=\"" + M_NS + "\" on the root element",
        )
    if qname.localname == "oMathPara":
        found = root.find(_m("oMath"))
        if found is None:
            found = next(iter(root.iter(_m("oMath"))), None)
        if found is None:
            raise EngineError(
                "OMML oMathPara does not contain an oMath element", "BAD_OMML"
            )
        return copy.deepcopy(found)
    return root


_ALIGNMENT_VALUES = {
    "left": "left",
    "right": "right",
    "center": "center",
    "centre": "center",
    "centerGroup": "centerGroup",
    "centergroup": "centerGroup",
}


def wrap_math_paragraph(omml: etree._Element, align: str = "center") -> etree._Element:
    """Wrap an ``<m:oMath>`` element in a display ``<m:oMathPara>``."""
    if omml is None or not isinstance(getattr(omml, "tag", None), str):
        raise EngineError("expected an OMML element", "BAD_OMML")
    qname = etree.QName(omml)
    if qname.namespace != M_NS or qname.localname not in ("oMath", "oMathPara"):
        raise EngineError(
            "expected an <m:oMath> or <m:oMathPara> element", "BAD_OMML"
        )
    alignment = _ALIGNMENT_VALUES.get(str(align))
    if alignment is None:
        raise EngineError(
            f"unknown math alignment {align!r}; use left, center or right",
            "BAD_ALIGN",
        )
    if qname.localname == "oMathPara":
        return copy.deepcopy(omml)
    paragraph = etree.Element(_m("oMathPara"), nsmap={"m": M_NS})
    properties = etree.SubElement(paragraph, _m("oMathParaPr"))
    jc = etree.SubElement(properties, _m("jc"))
    jc.set(_mval(), alignment)
    paragraph.append(copy.deepcopy(omml))
    return paragraph
