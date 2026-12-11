"""Tests for PDF geometry/layout verification."""

from __future__ import annotations

import sys
import unittest
from pathlib import Path

REPO = Path(__file__).resolve().parent.parent
ENGINE = REPO / "engine"
OUT = REPO / "tests" / "out" / "pdf-layout"
sys.path.insert(0, str(ENGINE))

import pdf_layout  # noqa: E402
from create import create_document  # noqa: E402
from pdf_verify import verify_pdf  # noqa: E402
from render import export_pdf  # noqa: E402


def _span(text, x, y, size=12.0, width=None):
    return {"text": text, "x": x, "y": y, "size": size,
            "width": width if width is not None else pdf_layout.estimate_text_width(text, size)}


def _section(margins=(2.0, 2.0, 2.0, 2.0)):
    top, right, bottom, left = margins
    return {"pageWidthCm": 21.0, "pageHeightCm": 29.7,
            "marginsCm": {"top": top, "right": right, "bottom": bottom, "left": left}}


class GeometryUnitTests(unittest.TestCase):
    def test_group_lines(self) -> None:
        spans = [_span("Hello", 100, 700), _span("world", 160, 700), _span("Next", 100, 680)]
        lines = pdf_layout._group_lines(spans)
        self.assertEqual(len(lines), 2)
        self.assertEqual(lines[0]["text"], "Helloworld")
        self.assertAlmostEqual(lines[0]["x2"], 160 + spans[1]["width"], places=0)

    def test_detect_table_grid(self) -> None:
        verticals = [(x - 0.5, 100, 1.0, 200) for x in (50, 150, 250)]
        horizontals = [(50, y - 0.5, 200, 1.0) for y in (100, 200, 300)]
        tables = pdf_layout._detect_tables(verticals + horizontals, page_width=595)
        self.assertEqual(len(tables), 1)
        self.assertEqual(tables[0]["columns"], 2)
        self.assertEqual(tables[0]["rows"], 2)
        self.assertTrue(tables[0]["approximate"])

    def test_left_margin_violation(self) -> None:
        geometry = {
            "width": 595.3, "height": 841.9,
            "spans": [_span("段落", 40, 700), _span("第二行", 40, 680)],
            "rectangles": [], "images": [],
        }
        result = pdf_layout.analyze_page(geometry, _section((2.0, 2.0, 2.0, 2.0)))
        kinds = [issue["kind"] for issue in result["issues"]]
        self.assertIn("contentLeftMargin", kinds)

    def test_table_outside_margins_is_warning(self) -> None:
        verticals = [(x - 0.5, 300, 1.0, 120) for x in (30, 200, 400)]
        horizontals = [(30, y - 0.5, 370, 1.0) for y in (300, 360, 420)]
        geometry = {
            "width": 595.3, "height": 841.9,
            "spans": [_span("正文", 90, 700), _span("第二行", 90, 680)],
            "rectangles": verticals + horizontals, "images": [],
        }
        result = pdf_layout.analyze_page(geometry, _section())
        kinds = [issue["kind"] for issue in result["issues"]]
        self.assertIn("tableOutsideMargins", kinds)
        table_issue = next(issue for issue in result["issues"] if issue["kind"] == "tableOutsideMargins")
        self.assertEqual(table_issue["severity"], "warning")


class LayoutEndToEndTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        OUT.mkdir(parents=True, exist_ok=True)
        cls.good_docx = OUT / "layout-good.docx"
        cls.good_pdf = OUT / "layout-good.pdf"
        if cls.good_docx.exists():
            cls.good_docx.unlink()
        spec = {
            "theme": "minimal",
            "blocks": [
                {"type": "heading", "level": 1, "text": "版式几何测试"},
                {"type": "paragraph", "text": "这是一段正常边距内的中文正文，用于验证几何解析能识别文本位置与行距。"},
                {"type": "paragraph", "text": "第二段正文继续验证段落间距与对齐。"},
                {"type": "table", "header": True, "columns": [{"width": 4}, {"width": 4}, {"width": 4}],
                 "rows": [["列A", "列B", "列C"], ["甲", "乙", "丙"], ["1", "2", "3"]]},
            ],
        }
        create_document({"baseDir": str(REPO), "path": str(cls.good_docx), "overwrite": True, "spec": spec})
        export_pdf(str(cls.good_docx), str(cls.good_pdf))

        cls.bad_docx = OUT / "layout-bad.docx"
        cls.bad_pdf = OUT / "layout-bad.pdf"
        if cls.bad_docx.exists():
            cls.bad_docx.unlink()
        bad_spec = {
            "theme": "minimal",
            "blocks": [
                {"type": "heading", "level": 1, "text": "越界测试"},
                {"type": "paragraph", "text": "这段文字使用负的左缩进，应该越过左页边距。",
                 "format": {"indent": {"left": -2.0}}},
            ],
        }
        create_document({"baseDir": str(REPO), "path": str(cls.bad_docx), "overwrite": True, "spec": bad_spec})
        export_pdf(str(cls.bad_docx), str(cls.bad_pdf))

    def test_geometry_checks_pass_for_normal_document(self) -> None:
        result = verify_pdf({"baseDir": str(REPO), "path": str(self.good_pdf),
                             "docx": str(self.good_docx), "pages": [1]})
        self.assertTrue(result["ok"], result["failedChecks"])
        layout = result["checks"]["layout"]
        self.assertTrue(layout["ok"])
        self.assertGreaterEqual(layout["summary"]["tablesDetected"], 1)
        page = result["pages"][0]["layout"]
        self.assertGreaterEqual(page["lines"], 3)
        self.assertIsNotNone(page["medianLineGapPt"])
        self.assertTrue(page["tables"])

    def test_margin_violation_is_detected(self) -> None:
        result = verify_pdf({"baseDir": str(REPO), "path": str(self.bad_pdf), "docx": str(self.bad_docx)})
        self.assertFalse(result["ok"])
        self.assertIn("layout", result["failedChecks"])
        kinds = [issue["kind"] for issue in result["checks"]["layout"]["issues"]]
        self.assertIn("contentLeftMargin", kinds)

    def test_layout_can_be_disabled(self) -> None:
        result = verify_pdf({"baseDir": str(REPO), "path": str(self.good_pdf), "layout": False})
        self.assertNotIn("layout", result["checks"])


if __name__ == "__main__":
    unittest.main(verbosity=2)
