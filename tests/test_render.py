"""End-to-end tests for engine/render.py.

Run from the repository root:

    $env:PYTHONUTF8='1'
    & 'C:\\Users\\luoda\\.dsh\\dsh-runtimes\\dsh-primary-runtime\\dependencies\\python\\python.exe' tests\\test_render.py

The suite builds a small two-page Chinese document under ``tests/out/render``,
exports it to PDF with Microsoft Word COM automation, renders PNG previews with
Windows.Data.Pdf and validates the generated images with Pillow.  It never
touches files outside ``tests/out/render``.
"""

from __future__ import annotations

import hashlib
import shutil
import sys
import time
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
ENGINE_DIR = ROOT / "engine"
if str(ENGINE_DIR) not in sys.path:
    sys.path.insert(0, str(ENGINE_DIR))

import render  # noqa: E402
from common import EngineError, add_page_number_text  # noqa: E402

from docx import Document  # noqa: E402
from docx.enum.text import WD_ALIGN_PARAGRAPH  # noqa: E402
from docx.shared import Pt  # noqa: E402
from PIL import Image, ImageStat  # noqa: E402

OUT_DIR = ROOT / "tests" / "out" / "render"
DOCX_PATH = OUT_DIR / "render-test.docx"
EXPORT_PDF = OUT_DIR / "export-test.pdf"
COMMAND_PDF = OUT_DIR / "command-export.pdf"
LO_PDF = OUT_DIR / "libreoffice-test.pdf"
PNG_SUBDIR = OUT_DIR / "png-direct"
REQUESTED_PREVIEW_WIDTH = 800


def _build_two_page_document(path: Path) -> None:
    """Create a 2-page docx with Chinese text, a table and a footer page field."""
    document = Document()
    section = document.sections[0]

    document.add_heading("Word Forge 渲染回归测试", level=0)
    document.add_paragraph(
        "第一页：这是用于验证 PDF 导出与 PNG 预览的中文段落。"
        "Rendering pipeline check: page one contains mixed Chinese and ASCII text."
    )
    paragraph = document.add_paragraph()
    run = paragraph.add_run("这是加粗的中文文本，用于确认字体回退与颜色渲染。")
    run.bold = True
    run.font.size = Pt(14)

    table = document.add_table(rows=3, cols=3)
    table.style = "Table Grid"
    rows = [
        ("序号", "项目", "状态"),
        ("1", "中文表格单元格", "通过"),
        ("2", "第二行 table row", "正常"),
    ]
    for row_index, row_values in enumerate(rows):
        for column_index, value in enumerate(row_values):
            table.cell(row_index, column_index).text = value

    footer_paragraph = section.footer.paragraphs[0]
    footer_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_page_number_text(footer_paragraph, "第 {page} 页 / 共 {pages} 页")

    document.add_page_break()
    document.add_heading("第二页：分页后的内容", level=1)
    document.add_paragraph(
        "第二页正文：确认分页、页脚页码域和中文渲染都正确。"
        "Page two content used for PNG preview verification."
    )
    document.add_paragraph("第二页结束。")
    document.save(str(path))


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


class RenderTest(unittest.TestCase):
    """End-to-end coverage of the render module on this machine."""

    export_result: dict | None = None

    @classmethod
    def setUpClass(cls) -> None:
        OUT_DIR.mkdir(parents=True, exist_ok=True)
        preview_root = OUT_DIR / ".wordx-preview"
        if preview_root.exists():
            shutil.rmtree(preview_root, ignore_errors=True)
        if PNG_SUBDIR.exists():
            shutil.rmtree(PNG_SUBDIR, ignore_errors=True)
        for stale in (DOCX_PATH, EXPORT_PDF, COMMAND_PDF, LO_PDF):
            if stale.exists():
                stale.unlink()
        _build_two_page_document(DOCX_PATH)
        print(f"[setup] test document: {DOCX_PATH}")

    # -- helpers ---------------------------------------------------------

    @classmethod
    def _ensure_export(cls) -> dict:
        if cls.export_result is None:
            cls.export_result = render.export_pdf(str(DOCX_PATH), str(EXPORT_PDF))
        return cls.export_result

    def _assert_png_not_blank(self, image_path: Path, page: int) -> None:
        self.assertTrue(image_path.is_file(), f"page {page} PNG is missing: {image_path}")
        self.assertGreater(image_path.stat().st_size, 1024, f"page {page} PNG is suspiciously small")
        with Image.open(image_path) as image:
            image.load()
            self.assertEqual(image.format, "PNG")
            gray = image.convert("L")
            deviation = ImageStat.Stat(gray).stddev[0]
        self.assertGreater(
            deviation,
            5.0,
            f"page {page} PNG looks blank (grayscale stddev={deviation:.2f})",
        )

    # -- tests -----------------------------------------------------------

    def test_01_export_pdf(self) -> None:
        source_hash = _sha256(DOCX_PATH)
        result = self._ensure_export()

        self.assertTrue(result.get("ok") is True)
        self.assertEqual(result["engine"], "word")
        self.assertEqual(result["pageCount"], 2)
        self.assertEqual(Path(result["pdf"]), EXPORT_PDF.resolve())
        self.assertTrue(EXPORT_PDF.is_file())
        self.assertEqual(EXPORT_PDF.read_bytes()[:5], b"%PDF-")
        self.assertEqual(_sha256(DOCX_PATH), source_hash, "the source .docx was modified by the export")
        print(f"[export] engine={result['engine']} pages={result['pageCount']} pdf={EXPORT_PDF}")

    def test_02_export_command_relative_paths(self) -> None:
        result = render.export_pdf_command(
            {
                "baseDir": str(OUT_DIR),
                "path": DOCX_PATH.name,
                "pdfPath": COMMAND_PDF.name,
                "timeoutMs": 180_000,
            }
        )
        self.assertTrue(result.get("ok") is True)
        self.assertEqual(result["engine"], "word")
        self.assertEqual(result["pageCount"], 2)
        self.assertEqual(Path(result["pdf"]), COMMAND_PDF.resolve())
        self.assertEqual(COMMAND_PDF.read_bytes()[:5], b"%PDF-")

    def test_03_preview_all_pages(self) -> None:
        result = render.preview_command(
            {
                "baseDir": str(OUT_DIR),
                "path": DOCX_PATH.name,
                "width": REQUESTED_PREVIEW_WIDTH,
            }
        )
        self.assertTrue(result.get("ok") is True)
        self.assertEqual(result["engine"], "word")
        self.assertEqual(result["pageCount"], 2)
        self.assertIn(".wordx-preview", result["outDir"])
        images = result["images"]
        self.assertEqual([image["page"] for image in images], [1, 2])
        for image in images:
            self.assertEqual(image["width"], REQUESTED_PREVIEW_WIDTH)
            self.assertGreater(image["height"], 200)
            self.assertGreater(image["bytes"], 1024)
            image_path = Path(image["path"])
            self.assertEqual(image_path.parent, Path(result["outDir"]))
            self._assert_png_not_blank(image_path, image["page"])
        print(f"[preview] outDir={result['outDir']} images={[i['path'] for i in images]}")

    def test_04_preview_selected_page(self) -> None:
        result = render.preview_command(
            {
                "baseDir": str(OUT_DIR),
                "path": DOCX_PATH.name,
                "pages": [2],
            }
        )
        self.assertTrue(result.get("ok") is True)
        self.assertEqual(result["pageCount"], 2)
        self.assertEqual(len(result["images"]), 1, "only page 2 should have been rendered")
        image = result["images"][0]
        self.assertEqual(image["page"], 2)
        self.assertEqual(image["width"], render.DEFAULT_PREVIEW_WIDTH)
        self._assert_png_not_blank(Path(image["path"]), 2)

    def test_05_render_pdf_pages_api(self) -> None:
        self._ensure_export()
        result = render.render_pdf_pages(str(EXPORT_PDF), str(PNG_SUBDIR), width=640, pages=[1])
        self.assertTrue(result.get("ok") is True)
        self.assertEqual(result["pageCount"], 2)
        self.assertEqual([image["page"] for image in result["images"]], [1])
        self.assertEqual(result["images"][0]["width"], 640)
        self._assert_png_not_blank(Path(result["images"][0]["path"]), 1)
        self.assertEqual(Path(result["images"][0]["path"]).parent, PNG_SUBDIR.resolve())

        warnings: list[str] = []
        self.assertEqual(render._pdf_page_count(EXPORT_PDF, 60.0, warnings), 2)

    def test_06_missing_files(self) -> None:
        missing = OUT_DIR / "does-not-exist.docx"
        with self.assertRaises(EngineError) as export_error:
            render.export_pdf(str(missing))
        self.assertEqual(export_error.exception.code, "FILE_NOT_FOUND")

        with self.assertRaises(EngineError) as preview_error:
            render.preview_command({"baseDir": str(OUT_DIR), "path": missing.name})
        self.assertEqual(preview_error.exception.code, "FILE_NOT_FOUND")

        with self.assertRaises(EngineError) as render_error:
            render.render_pdf_pages(str(OUT_DIR / "missing.pdf"), str(PNG_SUBDIR))
        self.assertEqual(render_error.exception.code, "FILE_NOT_FOUND")

    def test_07_page_arguments(self) -> None:
        # Every requested page is non-positive: fail fast, no renderer involved.
        with self.assertRaises(EngineError) as bad_pages:
            render.preview_command(
                {"baseDir": str(OUT_DIR), "path": DOCX_PATH.name, "pages": [0]}
            )
        self.assertEqual(bad_pages.exception.code, "BAD_PAGES")

        # An out-of-range page is ignored with a warning, the valid one renders.
        result = render.preview_command(
            {
                "baseDir": str(OUT_DIR),
                "path": DOCX_PATH.name,
                "pages": [2, 999],
                "width": 500,
            }
        )
        self.assertTrue(result.get("ok") is True)
        self.assertEqual([image["page"] for image in result["images"]], [2])
        warnings = result.get("warnings") or []
        self.assertTrue(
            any("999" in warning for warning in warnings),
            f"expected a warning about page 999, got {warnings}",
        )

        # A page list that only contains out-of-range pages cannot be rendered.
        with self.assertRaises(EngineError) as out_of_range:
            render.preview_command(
                {"baseDir": str(OUT_DIR), "path": DOCX_PATH.name, "pages": [999]}
            )
        self.assertEqual(out_of_range.exception.code, "BAD_PAGES")

    @unittest.skipUnless(
        render._find_soffice() is not None,
        "LibreOffice is not installed on this machine; the fallback export test is skipped",
    )
    def test_08_libreoffice_fallback(self) -> None:
        warnings: list[str] = []
        result = render._export_with_libreoffice(DOCX_PATH, LO_PDF, 240.0, warnings)
        self.assertEqual(result["engine"], "libreoffice")
        self.assertTrue(LO_PDF.is_file())
        self.assertEqual(LO_PDF.read_bytes()[:5], b"%PDF-")
        page_count = render._pdf_page_count(LO_PDF, 60.0, warnings)
        self.assertEqual(page_count, 2)


    def test_09_argument_validation(self) -> None:
        with self.assertRaises(EngineError) as timeout_error:
            render.preview_command(
                {"baseDir": str(OUT_DIR), "path": DOCX_PATH.name, "timeoutMs": "abc"}
            )
        self.assertEqual(timeout_error.exception.code, "BAD_TIMEOUT")

        with self.assertRaises(EngineError) as width_error:
            render.preview_command(
                {"baseDir": str(OUT_DIR), "path": DOCX_PATH.name, "width": "abc"}
            )
        self.assertEqual(width_error.exception.code, "BAD_WIDTH")

        with self.assertRaises(EngineError) as pages_error:
            render.preview_command(
                {"baseDir": str(OUT_DIR), "path": DOCX_PATH.name, "pages": "not-a-list"}
            )
        self.assertEqual(pages_error.exception.code, "BAD_PAGES")

        warnings: list[str] = []
        self.assertEqual(render._coerce_width(100, warnings), render.MIN_PREVIEW_WIDTH)
        self.assertEqual(render._coerce_width(99999, warnings), render.MAX_PREVIEW_WIDTH)
        self.assertEqual(len(warnings), 2)

    def test_10_no_renderer_error(self) -> None:
        original_word = render._find_word
        original_soffice = render._find_soffice
        original_powershell = render._system_powershell
        target = OUT_DIR / "no-renderer.pdf"
        try:
            render._find_word = lambda: None
            render._find_soffice = lambda: None
            render._system_powershell = lambda: render.SYSTEM_POWERSHELL.as_posix()
            with self.assertRaises(EngineError) as error:
                render.export_pdf(str(DOCX_PATH), str(target))
        finally:
            render._find_word = original_word
            render._find_soffice = original_soffice
            render._system_powershell = original_powershell
        self.assertEqual(error.exception.code, "NO_RENDERER")
        self.assertTrue(error.exception.hint, "NO_RENDERER must carry a hint")
        self.assertFalse(target.exists())

    def test_11_pdf_invalid(self) -> None:
        broken = OUT_DIR / "broken.pdf"
        broken.write_bytes(b"this file is definitely not a PDF document")
        try:
            with self.assertRaises(EngineError) as error:
                render.render_pdf_pages(str(broken), str(PNG_SUBDIR / "invalid"))
        finally:
            broken.unlink(missing_ok=True)
        self.assertEqual(error.exception.code, "PDF_INVALID")

    def test_12_render_timeout(self) -> None:
        powershell = render._system_powershell()
        if powershell is None:
            self.skipTest("Windows PowerShell is not available")
        started = time.monotonic()
        with self.assertRaises(EngineError) as error:
            render._run_process(
                [powershell, "-NoProfile", "-NonInteractive", "-Command", "Start-Sleep -Seconds 30"],
                1.0,
                what="timeout probe",
            )
        elapsed = time.monotonic() - started
        self.assertEqual(error.exception.code, "RENDER_TIMEOUT")
        self.assertLess(elapsed, 20.0, "the timed out process was not terminated promptly")


    def test_13_overwrite_existing_pages(self) -> None:
        self._ensure_export()
        target = OUT_DIR / "png-overwrite"
        first = render.render_pdf_pages(str(EXPORT_PDF), str(target), width=500, pages=[1, 2])
        self.assertTrue(first.get("ok") is True)
        first_mtimes = {
            image["page"]: Path(image["path"]).stat().st_mtime for image in first["images"]
        }
        self.assertEqual(sorted(first_mtimes), [1, 2])
        time.sleep(1.2)
        second = render.render_pdf_pages(str(EXPORT_PDF), str(target), width=500, pages=[1, 2])
        self.assertTrue(second.get("ok") is True)
        self.assertEqual([image["page"] for image in second["images"]], [1, 2])
        for image in second["images"]:
            path = Path(image["path"])
            self.assertEqual(path.parent, target.resolve())
            self.assertGreater(image["bytes"], 1024)
            self.assertGreater(
                path.stat().st_mtime,
                first_mtimes[image["page"]],
                f"page {image['page']} was not overwritten by the second render",
            )
            self._assert_png_not_blank(path, image["page"])


if __name__ == "__main__":
    unittest.main(verbosity=2)
