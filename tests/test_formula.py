# -*- coding: utf-8 -*-
"""Unit tests for ``engine/formula.py``.

Run from the repository root:

    $env:PYTHONUTF8='1'
    python tests\\test_formula.py

The tests import the engine modules directly through ``sys.path``.  Files
written by the tests all live in ``tests/out/formula/``.
"""

from __future__ import annotations

import sys
import unittest
from pathlib import Path
from unittest import mock

ROOT = Path(__file__).resolve().parents[1]
ENGINE_DIR = ROOT / "engine"
sys.path.insert(0, str(ENGINE_DIR))

from lxml import etree

from common import EngineError
import formula

M_NS = formula.M_NS
W_NS = formula.W_NS
W = "{%s}" % W_NS


def q(tag: str) -> str:
    return "{%s}%s" % (M_NS, tag)


def local(tag) -> str:
    return etree.QName(tag).localname


def child_names(element) -> list[str]:
    return [local(child.tag) for child in element if isinstance(child.tag, str)]


def text_of(element) -> str:
    return "".join(node.text or "" for node in element.iter(q("t")))


def run_styles(element) -> list[tuple[str, str | None]]:
    """Return ``(text, m:sty value)`` for every math run in document order."""
    styles: list[tuple[str, str | None]] = []
    for run in element.iter(q("r")):
        text = "".join(node.text or "" for node in run.iter(q("t")))
        sty = run.find("%s/%s" % (q("rPr"), q("sty")))
        value = sty.get(q("val")) if sty is not None else None
        styles.append((text, value))
    return styles


def runs_with_text(element, expected: str):
    return [run for run in element.iter(q("r")) if text_of(run) == expected]


#: Every case is (latex, expected direct child tag or None).  The table is the
#: primary ">= 15 LaTeX constructs" coverage requirement.
LATEX_CASES = [
    (r"\frac{a}{b}", "f"),
    (r"\dfrac{x+1}{2}", "f"),
    (r"\tfrac{1}{2}", "f"),
    (r"\sqrt{x}", "rad"),
    (r"\sqrt[3]{x+1}", "rad"),
    (r"x_i^2", "sSubSup"),
    (r"x^2", "sSup"),
    (r"x_1", "sSub"),
    (r"\sum_{i=1}^{n} a_i", "nary"),
    (r"\prod_{k=1}^{m} k", "nary"),
    (r"\int_0^1 x^2 dx", "nary"),
    (r"\oint_C \vec{F}\cdot d\vec{r}", "nary"),
    (r"\lim_{x \to 0} \frac{\sin x}{x}", "limLow"),
    (r"\sin\alpha + \cos\beta + \tan\theta", None),
    (r"\log_2 n + \ln x + \exp(y)", None),
    (r"\left( \frac{a}{b} \right)", "d"),
    (r"\left[ x + y \right]", "d"),
    (r"\left\{ x \right\}", "d"),
    (r"\left| x \right|", "d"),
    (r"\text{中文 or English}", None),
    (r"\mathrm{d}x", None),
    (r"\mathbf{v}", None),
    (r"\mathit{x}", None),
    (r"\overline{x} + \bar{y}", "bar"),
    (r"\vec{x} + \hat{y} + \dot{z} + \ddot{w} + \tilde{u}", "acc"),
    (r"\begin{matrix}1 & 2 \\ 3 & 4\end{matrix}", "m"),
    (r"\begin{pmatrix}a & b \\ c & d\end{pmatrix}", "d"),
    (r"\begin{bmatrix}a & b \\ c & d\end{bmatrix}", "d"),
    (r"\begin{vmatrix}a & b \\ c & d\end{vmatrix}", "d"),
    (r"\begin{cases} x, & x \geq 0 \\ -x, & x < 0 \end{cases}", "d"),
    (r"e^{i\pi} + 1 = 0", "sSup"),
    (r"f(x) = a_0 + a_1 x + a_2 x^2", None),
    (r"\alpha \beta \gamma \delta \Gamma \Delta \Omega \omega", None),
    (r"a \pm b \mp c \times d \cdot e \div f", None),
    (r"a \leq b \ge c \neq d \approx e \equiv f \sim g \propto h", None),
    (r"\to \rightarrow \leftarrow \Rightarrow \Leftarrow \leftrightarrow", None),
    (r"\infty \partial \nabla \in \notin \subset \subseteq \cup \cap \forall \exists", None),
    (r"x_{i}^{2} + y_{j}^{3}", "sSubSup"),
    (r"\quad x \qquad y", None),
    (r"\displaystyle \sum\limits_{i=1}^{n} a_i", "nary"),
]


class PublicApiTests(unittest.TestCase):
    """build_omml dispatch and validation."""

    def test_build_omml_latex(self):
        root = formula.build_omml({"latex": r"\frac{a}{b}"})
        self.assertEqual(root.tag, q("oMath"))
        self.assertIsNotNone(root.find(q("f")))
        self.assertIsNone(root.getparent())

    def test_build_omml_omml(self):
        xml = (
            '<m:oMath xmlns:m="http://schemas.openxmlformats.org/'
            'officeDocument/2006/math"><m:r><m:t>x</m:t></m:r></m:oMath>'
        )
        root = formula.build_omml({"omml": xml})
        self.assertEqual(root.tag, q("oMath"))
        self.assertEqual(text_of(root), "x")

    def test_build_omml_requires_exactly_one_source(self):
        cases = [
            {},
            {"latex": "", "mathml": "", "omml": ""},
            {"latex": None},
            {"latex": "x", "omml": "<m:oMath xmlns:m='%s'/>" % M_NS},
            {"latex": "x", "mathml": "<math/>"},
            {"other": "x"},
        ]
        for spec in cases:
            with self.subTest(spec=spec):
                with self.assertRaises(EngineError) as caught:
                    formula.build_omml(spec)
                self.assertEqual(caught.exception.code, "FORMULA_SOURCE")

    def test_build_omml_rejects_non_object_and_non_string(self):
        for spec in ([], "x", 42, None):
            with self.subTest(spec=spec):
                with self.assertRaises(EngineError) as caught:
                    formula.build_omml(spec)
                self.assertEqual(caught.exception.code, "FORMULA_SOURCE")
        with self.assertRaises(EngineError) as caught:
            formula.build_omml({"latex": 42})
        self.assertEqual(caught.exception.code, "FORMULA_SOURCE")

    def test_latex_to_omml_empty_input(self):
        for value in ("", "   ", "\n\t"):
            with self.subTest(value=repr(value)):
                with self.assertRaises(EngineError) as caught:
                    formula.latex_to_omml(value)
                self.assertEqual(caught.exception.code, "FORMULA_SOURCE")

    def test_latex_to_omml_accepts_empty_group(self):
        # Reasonable degradation: {} contains no math but must not crash.
        root = formula.latex_to_omml("{}")
        self.assertEqual(root.tag, q("oMath"))
        self.assertEqual(len(root), 0)


class LatexStructureTests(unittest.TestCase):
    """Structural assertions for the supported LaTeX subset."""

    def test_case_table_returns_oMath(self):
        self.assertGreaterEqual(len(LATEX_CASES), 15)
        for latex, expected in LATEX_CASES:
            with self.subTest(latex=latex):
                root = formula.latex_to_omml(latex)
                self.assertEqual(root.tag, q("oMath"))
                self.assertEqual(etree.QName(root).namespace, M_NS)
                if expected is not None:
                    self.assertIsNotNone(
                        root.find(q(expected)),
                        "expected m:%s in %r" % (expected, latex),
                    )

    def test_fraction_structure(self):
        root = formula.latex_to_omml(r"\frac{x+1}{y-2}")
        frac = root.find(q("f"))
        self.assertIsNotNone(frac)
        self.assertEqual(child_names(frac), ["fPr", "num", "den"])
        kind = frac.find("%s/%s" % (q("fPr"), q("type")))
        self.assertEqual(kind.get(q("val")), "bar")
        self.assertEqual(text_of(frac.find(q("num"))), "x+1")
        self.assertEqual(text_of(frac.find(q("den"))), "y\u22122")

    def test_nested_fraction_and_scripts(self):
        root = formula.latex_to_omml(r"\frac{a_i^2}{b}")
        num = root.find("%s/%s" % (q("f"), q("num")))
        self.assertIsNotNone(num.find(q("sSubSup")))

    def test_square_root_hides_degree(self):
        root = formula.latex_to_omml(r"\sqrt{x}")
        rad = root.find(q("rad"))
        self.assertEqual(child_names(rad), ["radPr", "deg", "e"])
        deg_hide = rad.find("%s/%s" % (q("radPr"), q("degHide")))
        self.assertEqual(deg_hide.get(q("val")), "1")
        self.assertEqual(len(rad.find(q("deg"))), 0)
        self.assertEqual(text_of(rad.find(q("e"))), "x")

    def test_nth_root_sets_degree(self):
        root = formula.latex_to_omml(r"\sqrt[3]{x+1}")
        rad = root.find(q("rad"))
        self.assertIsNotNone(rad)
        self.assertIsNone(rad.find("%s/%s" % (q("radPr"), q("degHide"))))
        self.assertEqual(child_names(rad), ["deg", "e"])
        self.assertEqual(text_of(rad.find(q("deg"))), "3")

    def test_superscript_subscript_structures(self):
        root = formula.latex_to_omml(r"x_i^2")
        node = root.find(q("sSubSup"))
        self.assertEqual(child_names(node), ["e", "sub", "sup"])
        self.assertEqual(text_of(node.find(q("e"))), "x")
        self.assertEqual(text_of(node.find(q("sub"))), "i")
        self.assertEqual(text_of(node.find(q("sup"))), "2")

        sup_root = formula.latex_to_omml(r"x^2")
        sup = sup_root.find(q("sSup"))
        self.assertEqual(child_names(sup), ["e", "sup"])

        sub_root = formula.latex_to_omml(r"x_1")
        sub = sub_root.find(q("sSub"))
        self.assertEqual(child_names(sub), ["e", "sub"])

    def test_script_applies_to_last_character_only(self):
        root = formula.latex_to_omml(r"ab^2")
        sup = root.find(q("sSup"))
        self.assertEqual(text_of(sup.find(q("e"))), "b")
        self.assertEqual(text_of(sup.find(q("sup"))), "2")

    def test_empty_script_degrades_gracefully(self):
        root = formula.latex_to_omml(r"x^{}")
        self.assertEqual(root.tag, q("oMath"))
        self.assertIsNone(root.find(q("sSup")))
        self.assertEqual(text_of(root), "x")

    def test_sum_uses_und_over_limits(self):
        root = formula.latex_to_omml(r"\sum_{i=1}^{n} a_i")
        nary = root.find(q("nary"))
        self.assertEqual(child_names(nary), ["naryPr", "sub", "sup", "e"])
        char = nary.find("%s/%s" % (q("naryPr"), q("chr")))
        self.assertEqual(char.get(q("val")), "\u2211")
        lim = nary.find("%s/%s" % (q("naryPr"), q("limLoc")))
        self.assertEqual(lim.get(q("val")), "undOvr")
        self.assertEqual(text_of(nary.find(q("sub"))), "i=1")
        self.assertEqual(text_of(nary.find(q("sup"))), "n")
        self.assertIsNotNone(nary.find("%s/%s" % (q("e"), q("sSub"))))

    def test_product_and_union_limits(self):
        for latex, expected in (
            (r"\prod_{k=1}^{m}", "\u220f"),
            (r"\bigcup_{i=1}^{n} A_i", "\u22c3"),
        ):
            with self.subTest(latex=latex):
                nary = formula.latex_to_omml(latex).find(q("nary"))
                self.assertEqual(
                    nary.find("%s/%s" % (q("naryPr"), q("chr"))).get(q("val")),
                    expected,
                )

    def test_integral_uses_subSup_limits(self):
        root = formula.latex_to_omml(r"\int_0^1 f(x)\,dx")
        nary = root.find(q("nary"))
        char = nary.find("%s/%s" % (q("naryPr"), q("chr")))
        self.assertEqual(char.get(q("val")), "\u222b")
        lim = nary.find("%s/%s" % (q("naryPr"), q("limLoc")))
        self.assertEqual(lim.get(q("val")), "subSup")
        self.assertEqual(text_of(nary.find(q("sub"))), "0")
        self.assertEqual(text_of(nary.find(q("sup"))), "1")

    def test_limits_are_hidden_when_missing(self):
        nary = formula.latex_to_omml(r"\sum").find(q("nary"))
        self.assertIsNotNone(nary)
        self.assertIsNotNone(
            nary.find("%s/%s" % (q("naryPr"), q("subHide")))
        )
        self.assertIsNotNone(
            nary.find("%s/%s" % (q("naryPr"), q("supHide")))
        )
        self.assertEqual(len(nary.find(q("sub"))), 0)
        self.assertEqual(len(nary.find(q("sup"))), 0)
        self.assertEqual(len(nary.find(q("e"))), 0)

        one_limit = formula.latex_to_omml(r"\int_a^b x").find(q("nary"))
        self.assertIsNone(one_limit.find("%s/%s" % (q("naryPr"), q("subHide"))))
        self.assertIsNone(one_limit.find("%s/%s" % (q("naryPr"), q("supHide"))))

    def test_lim_low(self):
        root = formula.latex_to_omml(r"\lim_{x \to 0} f(x)")
        low = root.find(q("limLow"))
        self.assertEqual(child_names(low), ["e", "lim"])
        self.assertEqual(text_of(low.find(q("e"))), "lim")
        self.assertIn("\u2192", text_of(low.find(q("lim"))))

    def test_function_names_are_upright_with_argument_spacing(self):
        root = formula.latex_to_omml(r"\sin x")
        styles = run_styles(root)
        self.assertIn(("sin", "p"), styles)
        # A thin space separates the function name from its argument.
        self.assertIn("\u2009", [text for text, _sty in styles])
        self.assertIn(("x", None), styles)

    def test_function_before_parenthesis_has_no_extra_space(self):
        root = formula.latex_to_omml(r"\sin(x)")
        texts = [text for text, _sty in run_styles(root)]
        self.assertEqual(texts[:2], ["sin", "("])

    def test_delimiters(self):
        root = formula.latex_to_omml(r"\left( \frac{a}{b} \right)")
        delim = root.find(q("d"))
        self.assertIsNotNone(delim)
        self.assertEqual(child_names(delim), ["dPr", "e"])
        self.assertEqual(
            delim.find("%s/%s" % (q("dPr"), q("begChr"))).get(q("val")), "("
        )
        self.assertEqual(
            delim.find("%s/%s" % (q("dPr"), q("endChr"))).get(q("val")), ")"
        )
        self.assertIsNotNone(delim.find("%s/%s" % (q("e"), q("f"))))

    def test_delimiter_variants(self):
        cases = [
            (r"\left[ x \right]", "[", "]"),
            (r"\left\{ x \right\}", "{", "}"),
            (r"\left| x \right|", "|", "|"),
            (r"\left. x \right|", "", "|"),
            (r"\left\langle x \right\rangle", "\u27e8", "\u27e9"),
        ]
        for latex, begin, end in cases:
            with self.subTest(latex=latex):
                delim = formula.latex_to_omml(latex).find(q("d"))
                self.assertEqual(
                    delim.find("%s/%s" % (q("dPr"), q("begChr"))).get(q("val")),
                    begin,
                )
                self.assertEqual(
                    delim.find("%s/%s" % (q("dPr"), q("endChr"))).get(q("val")),
                    end,
                )

    def test_greek_letters(self):
        mapping = {
            r"\alpha": "\u03b1",
            r"\beta": "\u03b2",
            r"\omega": "\u03c9",
            r"\Gamma": "\u0393",
            r"\Omega": "\u03a9",
            r"\pi": "\u03c0",
        }
        for command, expected in mapping.items():
            with self.subTest(command=command):
                self.assertEqual(text_of(formula.latex_to_omml(command)), expected)

    def test_common_symbols(self):
        mapping = {
            r"\pm": "\u00b1",
            r"\times": "\u00d7",
            r"\cdot": "\u22c5",
            r"\leq": "\u2264",
            r"\ne": "\u2260",
            r"\approx": "\u2248",
            r"\to": "\u2192",
            r"\infty": "\u221e",
            r"\partial": "\u2202",
            r"\nabla": "\u2207",
            r"\in": "\u2208",
            r"\cup": "\u222a",
            r"\forall": "\u2200",
        }
        for command, expected in mapping.items():
            with self.subTest(command=command):
                self.assertEqual(text_of(formula.latex_to_omml(command)), expected)

    def test_symbols_are_upright_and_greek_is_not(self):
        root = formula.latex_to_omml(r"\alpha \leq")
        style_by_text = dict(run_styles(root))
        self.assertIsNone(style_by_text["\u03b1"])
        self.assertEqual(style_by_text["\u2264"], "p")

    def test_text_command(self):
        root = formula.latex_to_omml(r"\text{中文 and English}")
        runs = list(root.iter(q("r")))
        self.assertEqual(len(runs), 1)
        text_node = runs[0].find(q("t"))
        self.assertEqual(text_node.text, "中文 and English")
        self.assertEqual(text_node.get("{http://www.w3.org/XML/1998/namespace}space"), "preserve")
        sty = runs[0].find("%s/%s" % (q("rPr"), q("sty")))
        self.assertEqual(sty.get(q("val")), "p")

    def test_cjk_characters_are_upright_with_east_asian_font(self):
        root = formula.latex_to_omml("速度 = 距离/时间")
        cjk_runs = [run for run in root.iter(q("r")) if "速度" in text_of(run)]
        self.assertEqual(len(cjk_runs), 1)
        run = cjk_runs[0]
        sty = run.find("%s/%s" % (q("rPr"), q("sty")))
        self.assertEqual(sty.get(q("val")), "p")
        fonts = run.find("%s/%s" % (W + "rPr", W + "rFonts"))
        self.assertIsNotNone(fonts)
        self.assertEqual(fonts.get(W + "eastAsia"), "宋体")

    def test_digits_are_upright(self):
        root = formula.latex_to_omml("3.14159")
        self.assertEqual(run_styles(root), [("3.14159", "p")])

    def test_mathrm_mathbf_mathit_styles(self):
        cases = [
            (r"\mathrm{abc}", {"abc"}, "p"),
            (r"\mathbf{v}", {"v"}, "b"),
            (r"\mathit{x}", {"x"}, "i"),
        ]
        for latex, expected_texts, expected_style in cases:
            with self.subTest(latex=latex):
                styles = run_styles(formula.latex_to_omml(latex))
                self.assertEqual({text for text, _ in styles}, expected_texts)
                self.assertEqual({style for _, style in styles}, {expected_style})

    def test_overline_uses_bar(self):
        root = formula.latex_to_omml(r"\overline{AB}")
        bar = root.find(q("bar"))
        self.assertEqual(child_names(bar), ["barPr", "e"])
        pos = bar.find("%s/%s" % (q("barPr"), q("pos")))
        self.assertEqual(pos.get(q("val")), "top")
        self.assertEqual(text_of(bar.find(q("e"))), "AB")

    def test_accents(self):
        cases = [
            (r"\bar{x}", "\u00af"),
            (r"\vec{F}", "\u20d7"),
            (r"\hat{x}", "\u0302"),
            (r"\dot{x}", "\u0307"),
            (r"\ddot{x}", "\u0308"),
            (r"\tilde{x}", "\u0303"),
        ]
        for latex, expected_char in cases:
            with self.subTest(latex=latex):
                root = formula.latex_to_omml(latex)
                accent = root.find(q("acc"))
                self.assertEqual(child_names(accent), ["accPr", "e"])
                char = accent.find("%s/%s" % (q("accPr"), q("chr")))
                self.assertEqual(char.get(q("val")), expected_char)

    def test_ignored_commands_are_safe(self):
        for latex in (
            r"\displaystyle x",
            r"x \, y \; z \! w",
            r"\quad x \qquad y",
            r"\sum\limits_{i=1}^{n} a_i",
            r"\sum\nolimits_{i=1}^{n} a_i",
        ):
            with self.subTest(latex=latex):
                root = formula.latex_to_omml(latex)
                self.assertEqual(root.tag, q("oMath"))


class MatrixTests(unittest.TestCase):
    """matrix / pmatrix / bmatrix / vmatrix / cases."""

    def test_plain_matrix(self):
        root = formula.latex_to_omml(
            r"\begin{matrix}1 & 2 \\ 3 & 4\end{matrix}"
        )
        matrix = root.find(q("m"))
        self.assertIsNotNone(matrix)
        self.assertEqual(child_names(matrix), ["mr", "mr"])
        rows = matrix.findall(q("mr"))
        self.assertEqual([len(row.findall(q("e"))) for row in rows], [2, 2])
        self.assertEqual(text_of(rows[0]), "12")

    def test_matrix_trailing_row_break_does_not_add_row(self):
        root = formula.latex_to_omml(r"\begin{matrix}1 & 2 \\\end{matrix}")
        matrix = root.find(q("m"))
        self.assertEqual(len(matrix.findall(q("mr"))), 1)

    def test_delimited_matrix_variants(self):
        cases = [
            (r"\begin{pmatrix}a & b \\ c & d\end{pmatrix}", "(", ")"),
            (r"\begin{bmatrix}a & b \\ c & d\end{bmatrix}", "[", "]"),
            (r"\begin{Bmatrix}a & b \\ c & d\end{Bmatrix}", "{", "}"),
            (r"\begin{vmatrix}a & b \\ c & d\end{vmatrix}", "|", "|"),
            (r"\begin{Vmatrix}a & b \\ c & d\end{Vmatrix}", "\u2016", "\u2016"),
        ]
        for latex, begin, end in cases:
            with self.subTest(latex=latex):
                root = formula.latex_to_omml(latex)
                delim = root.find(q("d"))
                self.assertIsNotNone(delim)
                self.assertEqual(
                    delim.find("%s/%s" % (q("dPr"), q("begChr"))).get(q("val")),
                    begin,
                )
                self.assertEqual(
                    delim.find("%s/%s" % (q("dPr"), q("endChr"))).get(q("val")),
                    end,
                )
                self.assertIsNotNone(delim.find("%s/%s" % (q("e"), q("m"))))

    def test_cases_uses_left_brace_and_left_aligned_columns(self):
        root = formula.latex_to_omml(
            r"f(x)=\begin{cases} x, & x \geq 0 \\ -x, & x < 0 \end{cases}"
        )
        delim = root.find(q("d"))
        self.assertIsNotNone(delim)
        self.assertEqual(
            delim.find("%s/%s" % (q("dPr"), q("begChr"))).get(q("val")), "{"
        )
        self.assertEqual(
            delim.find("%s/%s" % (q("dPr"), q("endChr"))).get(q("val")), ""
        )
        matrix = delim.find("%s/%s" % (q("e"), q("m")))
        self.assertIsNotNone(matrix)
        self.assertEqual(child_names(matrix), ["mPr", "mr", "mr"])
        count = matrix.find(
            "%s/%s/%s/%s/%s"
            % (q("mPr"), q("mcs"), q("mc"), q("mcPr"), q("count"))
        )
        self.assertEqual(count.get(q("val")), "2")
        jc = matrix.find(
            "%s/%s/%s/%s/%s"
            % (q("mPr"), q("mcs"), q("mc"), q("mcPr"), q("mcJc"))
        )
        self.assertEqual(jc.get(q("val")), "left")

    def test_matrix_inline_inside_delimiters(self):
        root = formula.latex_to_omml(
            r"\left(\begin{matrix}a & b \\ c & d\end{matrix}\right)"
        )
        delim = root.find(q("d"))
        self.assertIsNotNone(delim.find("%s/%s" % (q("e"), q("m"))))

    def test_nested_scripts_in_matrix_cell(self):
        root = formula.latex_to_omml(
            r"\begin{pmatrix}a_1 & b^2 \\ c & d\end{pmatrix}"
        )
        self.assertIsNotNone(root.find(".//" + q("sSub")))
        self.assertIsNotNone(root.find(".//" + q("sSup")))


class ErrorTests(unittest.TestCase):
    """Malformed input must raise clear EngineError values, never crash."""

    def test_unknown_command(self):
        with self.assertRaises(EngineError) as caught:
            formula.latex_to_omml(r"\frac{a}{b} + \notacommand{x}")
        self.assertEqual(caught.exception.code, "UNSUPPORTED_LATEX")
        self.assertIn("\\notacommand", caught.exception.message)

    def test_unknown_environment(self):
        with self.assertRaises(EngineError) as caught:
            formula.latex_to_omml(r"\begin{align} a &= b \end{align}")
        self.assertEqual(caught.exception.code, "UNSUPPORTED_LATEX")
        self.assertIn("align", caught.exception.message)

    def test_malformed_latex(self):
        cases = [
            (r"\frac{a}{b", "BAD_LATEX"),
            (r"a}", "BAD_LATEX"),
            (r"^2", "BAD_LATEX"),
            (r"x_", "BAD_LATEX"),
            (r"\left( x", "BAD_LATEX"),
            (r"x \right)", "BAD_LATEX"),
            (r"\begin{matrix}1 & 2", "BAD_LATEX"),
            (r"\begin{matrix}a\end{cases}", "BAD_LATEX"),
            (r"\sqrt[3{x}", "BAD_LATEX"),
            ("\\", "BAD_LATEX"),
        ]
        for latex, code in cases:
            with self.subTest(latex=latex):
                with self.assertRaises(EngineError) as caught:
                    formula.latex_to_omml(latex)
                self.assertEqual(caught.exception.code, code)

    def test_deeply_nested_input_raises_instead_of_recursion_error(self):
        latex = "{" * 300 + "x" + "}" * 300
        with self.assertRaises(EngineError) as caught:
            formula.latex_to_omml(latex)
        self.assertEqual(caught.exception.code, "BAD_LATEX")

    def test_misplaced_alignment_tab(self):
        with self.assertRaises(EngineError) as caught:
            formula.latex_to_omml("a & b")
        self.assertEqual(caught.exception.code, "BAD_LATEX")


class OmmlTests(unittest.TestCase):
    """Raw OMML pass-through validation."""

    OMML = (
        '<m:oMath xmlns:m="http://schemas.openxmlformats.org/'
        'officeDocument/2006/math">'
        "<m:sSup><m:e><m:r><m:t>x</m:t></m:r></m:e>"
        "<m:sup><m:r><m:t>2</m:t></m:r></m:sup></m:sSup></m:oMath>"
    )

    def test_valid_oMath(self):
        root = formula.omml_from_xml(self.OMML)
        self.assertEqual(root.tag, q("oMath"))
        self.assertIsNotNone(root.find(q("sSup")))
        self.assertIsNone(root.getparent())

    def test_oMathPara_is_unwrapped(self):
        xml = (
            '<m:oMathPara xmlns:m="http://schemas.openxmlformats.org/'
            'officeDocument/2006/math"><m:oMathParaPr>'
            '<m:jc m:val="center"/></m:oMathParaPr>'
            "<m:oMath><m:r><m:t>y</m:t></m:r></m:oMath></m:oMathPara>"
        )
        root = formula.omml_from_xml(xml)
        self.assertEqual(root.tag, q("oMath"))
        self.assertEqual(text_of(root), "y")

    def test_invalid_omml(self):
        cases = [
            "",
            "not xml <",
            '<m:oMath xmlns:m="%s"><m:r>' % M_NS,
            '<w:p xmlns:w="http://schemas.openxmlformats.org/officeDocument/2006/main"/>',
            "<oMath/>",
            "<m:oMathPara xmlns:m='%s'/>" % M_NS,
        ]
        for xml in cases:
            with self.subTest(xml=xml[:40]):
                with self.assertRaises(EngineError) as caught:
                    formula.omml_from_xml(xml)
                self.assertEqual(caught.exception.code, "BAD_OMML")

    def test_wrap_math_paragraph(self):
        omml = formula.latex_to_omml("x^2")
        paragraph = formula.wrap_math_paragraph(omml, "center")
        self.assertEqual(paragraph.tag, q("oMathPara"))
        self.assertEqual(child_names(paragraph), ["oMathParaPr", "oMath"])
        jc = paragraph.find("%s/%s" % (q("oMathParaPr"), q("jc")))
        self.assertEqual(jc.get(q("val")), "center")

    def test_wrap_math_paragraph_alignments(self):
        omml = formula.latex_to_omml("x")
        for align in ("left", "right", "center", "centerGroup"):
            with self.subTest(align=align):
                paragraph = formula.wrap_math_paragraph(omml, align)
                jc = paragraph.find("%s/%s" % (q("oMathParaPr"), q("jc")))
                self.assertEqual(jc.get(q("val")), align)
        with self.assertRaises(EngineError) as caught:
            formula.wrap_math_paragraph(omml, "sideways")
        self.assertEqual(caught.exception.code, "BAD_ALIGN")


class MathMLTests(unittest.TestCase):
    """MathML conversion through Office's MML2OMML.XSL."""

    MATHML = (
        '<math xmlns="http://www.w3.org/1998/Math/MathML">'
        "<mi>a</mi><mo>+</mo><mfrac><mi>b</mi><mi>c</mi></mfrac>"
        "<msqrt><mi>x</mi></msqrt></math>"
    )

    @classmethod
    def setUpClass(cls):
        cls.xsl = formula.find_mml2omml_xsl()

    def test_xsl_discovery(self):
        if self.xsl is None:
            self.skipTest("MML2OMML.XSL not installed")
        self.assertTrue(self.xsl.is_file())
        self.assertEqual(self.xsl.name, "MML2OMML.XSL")

    def test_convert_mathml(self):
        if self.xsl is None:
            self.skipTest("MML2OMML.XSL not installed")
        root = formula.mathml_to_omml(self.MATHML)
        self.assertEqual(root.tag, q("oMath"))
        self.assertIsNotNone(root.find(q("f")))
        self.assertIsNotNone(root.find(q("rad")))

    def test_convert_mathml_without_namespace(self):
        if self.xsl is None:
            self.skipTest("MML2OMML.XSL not installed")
        root = formula.mathml_to_omml(
            "<math><mfrac><mi>a</mi><mn>2</mn></mfrac></math>"
        )
        self.assertEqual(root.tag, q("oMath"))
        frac = root.find(q("f"))
        self.assertIsNotNone(frac)
        self.assertEqual(text_of(frac.find(q("num"))), "a")

    def test_convert_via_build_omml(self):
        if self.xsl is None:
            self.skipTest("MML2OMML.XSL not installed")
        root = formula.build_omml({"mathml": self.MATHML})
        self.assertEqual(root.tag, q("oMath"))

    def test_invalid_mathml(self):
        if self.xsl is None:
            self.skipTest("MML2OMML.XSL not installed")
        with self.assertRaises(EngineError) as caught:
            formula.mathml_to_omml("<math><mfrac></math>")
        self.assertEqual(caught.exception.code, "BAD_MATHML")

    def test_missing_stylesheet(self):
        with mock.patch.object(formula, "find_mml2omml_xsl", return_value=None):
            with self.assertRaises(EngineError) as caught:
                formula.mathml_to_omml("<math/>")
        self.assertEqual(caught.exception.code, "MATHML_UNAVAILABLE")
        self.assertIn("latex", (caught.exception.hint or "").lower())
        self.assertIn("omml", (caught.exception.hint or "").lower())


class XmlValidityTests(unittest.TestCase):
    """Generated markup must serialise, re-parse and use only known namespaces."""

    def test_generated_xml_serialises_and_reparses(self):
        for latex, _tag in LATEX_CASES:
            with self.subTest(latex=latex):
                root = formula.latex_to_omml(latex)
                payload = etree.tostring(root, encoding="utf-8")
                self.assertIn(b"oMath", payload)
                reparsed = etree.fromstring(payload)
                self.assertEqual(reparsed.tag, q("oMath"))

    def test_generated_tags_use_known_namespaces(self):
        root = formula.latex_to_omml(r"\text{中文} \frac{a}{b} \sum_{i=1}^{n}")
        allowed = {M_NS, W_NS}
        for node in root.iter():
            if not isinstance(node.tag, str):
                continue
            namespace = etree.QName(node).namespace
            self.assertIn(namespace, allowed, node.tag)

    def test_math_run_child_order(self):
        root = formula.latex_to_omml(r"\text{中文}")
        run = next(iter(root.iter(q("r"))))
        self.assertEqual([local(child.tag) for child in run], ["rPr", "rPr", "t"])
        self.assertEqual(etree.QName(run[0]).namespace, M_NS)
        self.assertEqual(etree.QName(run[1]).namespace, W_NS)

    def test_structure_child_orders(self):
        checks = [
            (r"\frac{a}{b}", q("f"), ["fPr", "num", "den"]),
            (r"\sqrt{x}", q("rad"), ["radPr", "deg", "e"]),
            (r"\sqrt[3]{x}", q("rad"), ["deg", "e"]),
            (r"x_i^2", q("sSubSup"), ["e", "sub", "sup"]),
            (r"\sum_{i=1}^{n} x", q("nary"), ["naryPr", "sub", "sup", "e"]),
            (r"\lim_{x \to 0}", q("limLow"), ["e", "lim"]),
            (r"\left( x \right)", q("d"), ["dPr", "e"]),
            (r"\bar{x}", q("acc"), ["accPr", "e"]),
            (r"\overline{x}", q("bar"), ["barPr", "e"]),
            (r"\begin{matrix}a & b\end{matrix}", q("m"), ["mr"]),
        ]
        for latex, tag, expected in checks:
            with self.subTest(latex=latex):
                root = formula.latex_to_omml(latex)
                node = root.find(tag)
                self.assertIsNotNone(node, latex)
                self.assertEqual(child_names(node), expected)

    def test_all_nodes_have_valid_omml_local_names(self):
        known = {
            "oMath", "oMathPara", "oMathParaPr", "jc",
            "r", "rPr", "t", "sty", "nor", "scr", "lit", "brk", "aln",
            "f", "fPr", "type", "num", "den",
            "rad", "radPr", "degHide", "deg", "e",
            "sSup", "sSupPr", "sup", "sSub", "sSubPr", "sub",
            "sSubSup", "sSubSupPr", "nary", "naryPr", "chr", "limLoc",
            "grow", "subHide", "supHide", "ctrlPr",
            "d", "dPr", "begChr", "endChr", "sepChr", "shp",
            "acc", "accPr", "bar", "barPr", "pos",
            "m", "mPr", "mr", "mcs", "mc", "mcPr", "count", "mcJc",
            "limLow", "limLowPr", "lim", "func", "funcPr", "fName",
            "eqArr", "eqArrPr", "groupChr", "groupChrPr",
        }
        for latex, _tag in LATEX_CASES:
            with self.subTest(latex=latex):
                root = formula.latex_to_omml(latex)
                for node in root.iter():
                    if not isinstance(node.tag, str):
                        continue
                    namespace = etree.QName(node).namespace
                    name = local(node.tag)
                    if namespace == M_NS:
                        self.assertIn(name, known, latex)
                    else:
                        self.assertEqual(namespace, W_NS, latex)
                        self.assertIn(name, {"rPr", "rFonts"}, latex)


class DocumentIntegrationTests(unittest.TestCase):
    """Append generated math to a real python-docx document and reopen it."""

    def test_document_roundtrip(self):
        from docx import Document
        from docx.enum.text import WD_ALIGN_PARAGRAPH

        out_dir = ROOT / "tests" / "out" / "formula"
        out_dir.mkdir(parents=True, exist_ok=True)
        path = out_dir / "test_formula_roundtrip.docx"

        document = Document()
        document.add_paragraph("公式集成测试")
        formulas = [
            formula.latex_to_omml(r"\frac{-b \pm \sqrt{b^2-4ac}}{2a}"),
            formula.latex_to_omml(r"\sum_{i=1}^{n} a_i^2"),
            formula.latex_to_omml(r"\begin{pmatrix}1 & 0 \\ 0 & 1\end{pmatrix}"),
            formula.latex_to_omml(r"\text{面积} = \pi r^2"),
        ]
        for omml in formulas:
            paragraph = document.add_paragraph()
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            paragraph._p.append(omml)

        inline = document.add_paragraph("内联 ")
        inline._p.append(formula.latex_to_omml(r"E=mc^2"))
        inline.add_run(" 结束")

        display_paragraph = formula.wrap_math_paragraph(
            formula.latex_to_omml(r"\int_0^1 x\,dx = \frac{1}{2}")
        )
        container = document.add_paragraph()
        container._p.append(display_paragraph)

        document.save(str(path))
        self.assertTrue(path.is_file())

        reopened = Document(str(path))
        math_nodes = list(
            reopened.element.body.iter(q("oMath"))
        )
        self.assertEqual(len(math_nodes), 6)
        omath_para = reopened.element.body.find(".//" + q("oMathPara"))
        self.assertIsNotNone(omath_para)

        # The saved package stays well-formed OOXML and carries the math markup.
        import zipfile

        with zipfile.ZipFile(path) as archive:
            document_xml = archive.read("word/document.xml")
        self.assertIn(b"oMath", document_xml)
        etree.fromstring(document_xml)


def main() -> int:
    suite = unittest.TestLoader().loadTestsFromModule(sys.modules[__name__])
    runner = unittest.TextTestRunner(verbosity=2)
    result = runner.run(suite)
    return 0 if result.wasSuccessful() else 1


if __name__ == "__main__":
    raise SystemExit(main())
