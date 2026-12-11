"""End-to-end tests for the Word Forge create/read/edit engine contract."""

from __future__ import annotations

import json
import subprocess
import sys
import unittest
from pathlib import Path

REPO = Path(__file__).resolve().parent.parent
ENGINE = REPO / "engine"
OUT = REPO / "tests" / "out" / "engine"
sys.path.insert(0, str(ENGINE))

from create import create_document  # noqa: E402
from edit import edit_document  # noqa: E402
from read import read_document  # noqa: E402


def make_image(path: Path) -> Path:
    from PIL import Image, ImageDraw

    image = Image.new("RGB", (600, 300), "white")
    draw = ImageDraw.Draw(image)
    draw.rectangle([5, 5, 595, 295], outline=(31, 78, 121), width=3)
    draw.line([40, 240, 180, 120, 340, 220, 560, 80], fill=(46, 117, 182), width=5)
    path.parent.mkdir(parents=True, exist_ok=True)
    image.save(path)
    return path


def base_spec(image: Path) -> dict:
    return {
        "theme": "chinese-report",
        "properties": {"title": "引擎测试", "author": "Word Forge tests"},
        "footer": {"text": "第 {page} 页 共 {pages} 页", "align": "center", "size": 9},
        "blocks": [
            {"type": "title", "text": "Word Forge 引擎测试"},
            {"type": "subtitle", "text": "create / read / edit 契约"},
            {"type": "toc", "title": "目录", "levels": "1-2"},
            {"type": "heading", "level": 1, "text": "一、文字"},
            {"type": "paragraph", "text": "普通段落，包含 **加粗**、*斜体* 与 `代码`。"},
            {
                "type": "paragraph",
                "runs": [
                    {"text": "红色", "color": "#C00000", "size": "16pt"},
                    {"text": "与上标", "bold": True},
                    {"text": "2", "superscript": True},
                ],
            },
            {"type": "heading", "level": 2, "text": "1.1 列表"},
            {"type": "list", "ordered": False, "items": ["项一", "项二"]},
            {"type": "heading", "level": 1, "text": "二、表格与图片"},
            {
                "type": "table",
                "header": True,
                "zebra": True,
                "caption": "表 1 测试表",
                "columns": [{"width": 4}, {"width": 4}, {"width": 4}, {"width": 4}],
                "rows": [
                    ["A", "B", "C", "D"],
                    ["a1", "b1", {"text": "跨行", "rowspan": 2}, "d1"],
                    ["a2", "b2", "", "d2"],
                    [{"text": "跨列", "colspan": 2}, "c3", "d3"],
                ],
            },
            {"type": "image", "path": str(image), "width": 10, "caption": "图 1 测试图"},
            {"type": "formula", "latex": r"\frac{a+b}{2} = \sqrt{x^2}", "number": "1-1"},
            {"type": "pageBreak"},
            {"type": "section", "page": {"orientation": "landscape"}},
            {"type": "heading", "level": 1, "text": "三、横向页"},
            {"type": "paragraph", "text": "这一段位于横向 A4 页面。"},
        ],
    }


class EngineContractTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        OUT.mkdir(parents=True, exist_ok=True)
        cls.image = make_image(OUT / "figure.png")
        cls.docx = OUT / "contract.docx"
        if cls.docx.exists():
            cls.docx.unlink()
        cls.created = create_document(
            {"baseDir": str(REPO), "path": str(cls.docx), "overwrite": True, "spec": base_spec(cls.image)}
        )

    def test_create_result(self) -> None:
        result = self.created
        self.assertTrue(result["ok"])
        self.assertTrue(self.docx.is_file())
        self.assertGreater(result["bytes"], 5000)
        stats = result["stats"]
        self.assertGreaterEqual(stats["paragraphs"], 10)
        self.assertEqual(stats["tables"], 1)
        self.assertEqual(stats["images"], 1)
        self.assertEqual(stats["formulas"], 1)
        self.assertEqual(stats["sections"], 2)

    def test_read_json(self) -> None:
        result = read_document({"baseDir": str(REPO), "path": str(self.docx), "format": "json", "include": {"styles": True}})
        self.assertTrue(result["ok"])
        paragraphs = result["paragraphs"]
        self.assertEqual(paragraphs[0]["style"], "Title")
        self.assertEqual(paragraphs[0]["text"], "Word Forge 引擎测试")
        heading = next(p for p in paragraphs if p.get("outlineLevel") == 1)
        self.assertTrue(heading["style"].startswith("Heading"))
        self.assertTrue(any(p.get("runs") and any(run.get("bold") for run in p["runs"]) for p in paragraphs))
        self.assertTrue(any(p.get("hasMath") for p in paragraphs))
        self.assertTrue(any(p.get("hasImage") for p in paragraphs))
        self.assertEqual(len(result["sections"]), 2)
        self.assertEqual(result["sections"][1]["orientation"], "landscape")
        table = result["tables"][0]
        self.assertEqual(table["columns"], 4)
        self.assertTrue(table["headerRow"])
        flat = [cell for row in table["cells"] for cell in row]
        self.assertTrue(any(cell.get("rowspan", 1) >= 2 for cell in flat))
        self.assertTrue(any(cell.get("colspan", 1) >= 2 for cell in flat))
        self.assertTrue(any(cell.get("shading") for cell in flat))
        self.assertGreaterEqual(result["images"][0]["widthCm"], 9.0)
        self.assertEqual(result["formulaCount"], 1)
        self.assertTrue(result["footers"][0]["hasPageFields"])
        self.assertIn("styles", result)

    def test_read_text_modes(self) -> None:
        markdown = read_document({"baseDir": str(REPO), "path": str(self.docx), "format": "markdown"})
        self.assertEqual(markdown["format"], "markdown")
        self.assertIn("# ", markdown["content"])
        self.assertIn("|", markdown["content"])
        outline = read_document({"baseDir": str(REPO), "path": str(self.docx), "format": "outline"})
        self.assertIn("一、文字", outline["content"])
        self.assertNotIn("level\": 9", json.dumps(outline))
        text = read_document({"baseDir": str(REPO), "path": str(self.docx), "format": "text", "maxChars": 120})
        self.assertTrue(text["truncated"])
        self.assertLessEqual(len(text["content"]), 140)

    def test_edit_operations(self) -> None:
        source = OUT / "contract.docx"
        target = OUT / "contract-edited.docx"
        if target.exists():
            target.unlink()
        result = edit_document(
            {
                "baseDir": str(REPO),
                "path": str(source),
                "outputPath": str(target),
                "operations": [
                    {"op": "set_text", "target": {"paragraph": 5}, "text": "被替换的段落文本"},
                    {"op": "replace", "find": "项一", "replace": "第一项"},
                    {"op": "set_paragraph_format", "target": {"paragraph": 6}, "format": {"align": "center"}},
                    {"op": "set_run_format", "target": {"paragraph": 5}, "run": "all", "format": {"italic": True}},
                    {"op": "insert_blocks", "target": {"paragraph": 6}, "position": "after", "blocks": [
                        {"type": "heading", "level": 2, "text": "1.2 新增小节"},
                        {"type": "paragraph", "text": "插入的段落。"},
                    ]},
                    {"op": "set_cell", "table": 0, "row": 3, "col": 0, "cell": {"text": "改", "bold": True}},
                    {"op": "set_style", "name": "Heading 2", "color": "#008000"},
                    {"op": "set_page", "section": 0, "page": {"margins": {"top": 2.2, "bottom": 2.2}}},
                    {"op": "set_footer", "section": 0, "footer": {"text": "测试页脚 {page}", "align": "right"}},
                    {"op": "delete", "target": {"paragraph": 8}},
                    {"op": "append_blocks", "blocks": [{"type": "paragraph", "text": "结尾段落。"}]},
                ],
            }
        )
        self.assertTrue(result["ok"])
        self.assertFalse(result["inPlace"])
        self.assertEqual(len(result["applied"]), 11)
        self.assertTrue(target.is_file())
        after = read_document({"baseDir": str(REPO), "path": str(target), "format": "json"})
        texts = [p["text"] for p in after["paragraphs"]]
        self.assertTrue(any("被替换的段落文本" in text for text in texts))
        self.assertTrue(any("第一项" in text for text in texts))
        self.assertTrue(any(text == "1.2 新增小节" for text in texts))
        self.assertTrue(any(text == "结尾段落。" for text in texts))
        self.assertFalse(any("项一" == text for text in texts))
        self.assertEqual(after["tables"][0]["cells"][3][0]["text"], "改")
        self.assertIn("测试页脚", json.dumps(after["footers"], ensure_ascii=False))
        self.assertAlmostEqual(after["sections"][0]["marginsCm"]["top"], 2.2, places=1)

    def test_engine_cli_contract(self) -> None:
        request = json.dumps({"baseDir": str(REPO), "path": str(self.docx), "format": "json"})
        completed = subprocess.run(
            [sys.executable, str(ENGINE / "word_engine.py"), "read"],
            input=request.encode("utf-8"),
            capture_output=True,
            timeout=120,
        )
        self.assertEqual(completed.returncode, 0, completed.stderr.decode("utf-8", "replace"))
        payload = json.loads(completed.stdout.decode("utf-8"))
        self.assertTrue(payload["ok"])
        self.assertIn("paragraphs", payload)


if __name__ == "__main__":
    unittest.main(verbosity=2)
