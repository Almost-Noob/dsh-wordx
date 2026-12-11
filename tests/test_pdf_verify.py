"""Tests for direct PDF verification (branch feature)."""

from __future__ import annotations

import json
import subprocess
import sys
import unittest
from pathlib import Path

REPO = Path(__file__).resolve().parent.parent
ENGINE = REPO / "engine"
OUT = REPO / "tests" / "out" / "pdfverify"
sys.path.insert(0, str(ENGINE))

from common import EngineError  # noqa: E402
from create import create_document  # noqa: E402
from pdf_verify import estimate_image_tokens, estimate_tokens, verify_pdf  # noqa: E402
from render import export_pdf  # noqa: E402


def build_spec() -> dict:
    return {
        "theme": "academic",
        "properties": {"title": "PDF 直接校验测试", "author": "Word Forge tests"},
        "footer": {"text": "{page} / {pages}", "align": "center", "size": 9},
        "blocks": [
            {"type": "title", "text": "PDF 直接校验测试"},
            {"type": "subtitle", "text": "从 PDF 提取页数、页面尺寸、文本与目录页码"},
            {"type": "pageBreak"},
            {"type": "toc", "title": "目录", "levels": "1-2"},
            {"type": "pageBreak"},
            {"type": "heading", "level": 1, "text": "第一章 概述"},
            {"type": "paragraph", "text": "这是一段用于校验 PDF 文本抽取的中文正文。"},
            {"type": "heading", "level": 2, "text": "1.1 小节"},
            {"type": "paragraph", "text": "小节正文包含 English words and digits 2026。"},
            {"type": "heading", "level": 1, "text": "第二章 数据"},
            {
                "type": "table",
                "header": True,
                "columns": [{"width": 4}, {"width": 4}, {"width": 4}],
                "rows": [["列A", "列B", "列C"], ["甲", "乙", "丙"]],
            },
            {"type": "heading", "level": 1, "text": "第三章 结论"},
            {"type": "paragraph", "text": "结论段落。公式在 PDF 文本抽取中可能不是纯文本，因此跳过。"},
            {"type": "formula", "latex": "E = mc^2", "display": True},
            {"type": "section", "page": {"orientation": "landscape"}},
            {"type": "heading", "level": 1, "text": "第四章 横向附录"},
            {"type": "paragraph", "text": "本页为横向 A4 页面，用于校验页面尺寸与方向。"},
        ],
    }


class PdfVerifyTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        OUT.mkdir(parents=True, exist_ok=True)
        cls.docx = OUT / "verify.docx"
        cls.pdf = OUT / "verify.pdf"
        for path in (cls.docx, cls.pdf):
            if path.exists():
                path.unlink()
        cls.created = create_document({"baseDir": str(REPO), "path": str(cls.docx), "overwrite": True, "spec": build_spec()})
        cls.exported = export_pdf(str(cls.docx), str(cls.pdf))

    def test_verify_structure(self) -> None:
        result = verify_pdf({
            "baseDir": str(REPO),
            "path": str(self.pdf),
            "docx": str(self.docx),
            "expect": ["第一章 概述", "第二章 数据", "第四章 横向附录"],
            "expectPageCount": self.exported["pageCount"],
        })
        self.assertTrue(result["ok"], json.dumps(result["checks"], ensure_ascii=False)[:2000])
        self.assertEqual(result["pageCount"], self.exported["pageCount"])
        sizes = result["pageSizes"]
        portrait = [key for key in sizes if key.startswith("21.0x29.7")]
        landscape = [key for key in sizes if key.startswith("29.7x21.0")]
        self.assertTrue(portrait, f"missing portrait A4 in {sizes}")
        self.assertTrue(landscape, f"missing landscape A4 in {sizes}")
        self.assertTrue(result["checks"]["toc"]["ok"])
        self.assertGreaterEqual(len(result["checks"]["toc"]["entries"]), 3)
        self.assertTrue(result["checks"]["docxText"]["ok"])
        self.assertGreater(result["checks"]["docxText"]["comparedParagraphs"], 5)
        self.assertTrue(result["checks"]["expect"]["ok"])
        self.assertEqual(result["checks"]["pageCount"]["ok"], True)
        first = result["pages"][0]
        self.assertGreater(first["textChars"], 0)
        self.assertTrue(first["textPreview"])
        self.assertIn("PDF 直接校验测试", first["textPreview"] + "".join(p["textPreview"] for p in result["pages"]))
        self.assertTrue(any(page["fonts"] for page in result["pages"]))

    def test_token_estimate(self) -> None:
        result = verify_pdf({"baseDir": str(REPO), "path": str(self.pdf)})
        estimate = result["tokenEstimate"]
        text_tokens = estimate["pdfText"]["estimatedTokensAllPages"]
        images = estimate["screenshots"]
        self.assertGreater(text_tokens, 0)
        self.assertGreaterEqual(len(images), 2)
        self.assertLess(text_tokens, images[0]["tokensAllPages"])
        self.assertLess(images[0]["tokensPerPage"], images[1]["tokensPerPage"])
        # Formula sanity: CJK text is roughly one token per character.
        self.assertGreaterEqual(estimate_tokens("中文测试"), 3)
        self.assertGreater(estimate_image_tokens(1200, 1697), 2000)

    def test_expect_failure_is_reported(self) -> None:
        result = verify_pdf({
            "baseDir": str(REPO),
            "path": str(self.pdf),
            "expect": ["这段文字不存在于文档XYZ"],
        })
        self.assertFalse(result["ok"])
        self.assertIn("expect", result["failedChecks"])
        self.assertEqual(result["checks"]["expect"]["missing"], ["这段文字不存在于文档XYZ"])

    def test_stale_pdf_detection(self) -> None:
        """A PDF exported before a DOCX edit must be reported as stale."""
        import shutil

        from edit import edit_document

        stale_docx = OUT / "stale.docx"
        shutil.copyfile(self.docx, stale_docx)
        edit_document({
            "baseDir": str(REPO),
            "path": str(stale_docx),
            "operations": [{"op": "set_text", "target": {"find": "结论段落。"}, "text": "这是导出后才改的结论段落。"}],
        })
        result = verify_pdf({"baseDir": str(REPO), "path": str(self.pdf), "docx": str(stale_docx)})
        self.assertFalse(result["ok"])
        self.assertIn("docxText", result["failedChecks"])
        self.assertGreaterEqual(result["checks"]["docxText"]["missingCount"], 1)

    def test_page_subset_checks_whole_document(self) -> None:
        """Detail pages can be a subset while cross-checks still use the whole PDF."""
        result = verify_pdf({
            "baseDir": str(REPO),
            "path": str(self.pdf),
            "docx": str(self.docx),
            "pages": [3],
        })
        self.assertTrue(result["ok"], json.dumps(result["failedChecks"], ensure_ascii=False))
        self.assertEqual(result["detailPages"], [3])
        self.assertEqual(len(result["checkedPages"]), self.exported["pageCount"])
        self.assertTrue(result["checks"]["docxText"]["ok"])
        self.assertTrue(result["checks"]["toc"]["ok"])
        # Whole-document page sizes stay visible even for a single-page detail.
        self.assertIn("29.7x21.0cm", result["pageSizes"])
        self.assertEqual(len(result["pages"]), 1)
        self.assertLess(len(json.dumps(result, ensure_ascii=False)), 4000)

    def test_page_scoped_expect(self) -> None:
        page_scoped = verify_pdf({
            "baseDir": str(REPO),
            "path": str(self.pdf),
            "pages": [3],
            "expect": ["PDF 直接校验测试"],  # this text lives on page 1, not page 3
        })
        self.assertEqual(page_scoped["checks"]["expect"]["scope"], "selected")
        self.assertFalse(page_scoped["checks"]["expect"]["ok"])
        document_scope = verify_pdf({
            "baseDir": str(REPO),
            "path": str(self.pdf),
            "pages": [3],
            "expect": ["PDF 直接校验测试"],
            "expectScope": "all",
        })
        self.assertEqual(document_scope["checks"]["expect"]["scope"], "all")
        self.assertTrue(document_scope["checks"]["expect"]["ok"])
        self.assertEqual(document_scope["checks"]["expect"]["found"]["PDF 直接校验测试"], [1])

    def test_missing_and_invalid_files(self) -> None:
        with self.assertRaises(EngineError) as context:
            verify_pdf({"baseDir": str(REPO), "path": str(OUT / "missing.pdf")})
        self.assertEqual(context.exception.code, "FILE_NOT_FOUND")
        fake = OUT / "fake.pdf"
        fake.write_bytes(b"not a pdf")
        with self.assertRaises(EngineError) as context:
            verify_pdf({"baseDir": str(REPO), "path": str(fake)})
        self.assertEqual(context.exception.code, "PDF_INVALID")
        text_file = OUT / "note.txt"
        text_file.write_text("hello", encoding="utf-8")
        with self.assertRaises(EngineError) as context:
            verify_pdf({"baseDir": str(REPO), "path": str(text_file)})
        self.assertEqual(context.exception.code, "NOT_PDF")

    def test_cli_contract(self) -> None:
        request = json.dumps({
            "baseDir": str(REPO),
            "path": str(self.pdf),
            "docx": str(self.docx),
            "expect": ["第一章 概述"],
        }, ensure_ascii=False)
        completed = subprocess.run(
            [sys.executable, str(ENGINE / "word_engine.py"), "verify"],
            input=request.encode("utf-8"),
            capture_output=True,
            timeout=180,
        )
        self.assertEqual(completed.returncode, 0, completed.stderr.decode("utf-8", "replace"))
        payload = json.loads(completed.stdout.decode("utf-8"))
        self.assertTrue(payload["ok"])
        self.assertIn("tokenEstimate", payload)


if __name__ == "__main__":
    unittest.main(verbosity=2)
