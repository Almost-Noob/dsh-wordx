"""Tests for ``engine/read.py``.

The fixture document is generated with python-docx / lxml, then read back with
``read_document``.  Run from the repository root::

    $env:PYTHONUTF8='1'
    & 'C:\\Users\\luoda\\.dsh\\dsh-runtimes\\dsh-primary-runtime\\dependencies\\python\\python.exe' tests\\test_read.py
"""

from __future__ import annotations

import json
import os
import subprocess
import sys
import unittest
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
ENGINE_DIR = REPO_ROOT / "engine"
TESTS_DIR = Path(__file__).resolve().parent
OUT_DIR = TESTS_DIR / "out" / "read"
FIXTURE_DIR = TESTS_DIR / "fixtures" / "read"
SAMPLE_PATH = OUT_DIR / "sample.docx"
PICTURE_PATH = OUT_DIR / "sample-picture.png"

sys.path.insert(0, str(ENGINE_DIR))

from docx import Document
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor
from PIL import Image as PILImage

from common import (
    M_NS,
    add_page_number_text,
    docx_app_properties,
    set_cell_shading,
    set_repeat_table_header,
)
from read import read_document

RELATIVE_SAMPLE = "tests/out/read/sample.docx"

#: Paragraph indexes in the generated fixture document (documented on purpose:
#: the JSON contract promises stable body-order indexes).
P_HEADING_ONE = 0
P_HEADING_TWO = 1
P_CUSTOM_OUTLINE = 2
P_FORMATTED = 3
P_TAB = 4
P_PAGE_BREAK = 5
P_FORMULA = 6
P_IMAGE = 7
P_STYLED = 8
P_LIST = 9
P_FIELD = 10
P_TOC = 11
P_TOC_DIRECT = 12
P_SECTION_BREAK = 13
P_SECOND_SECTION = 14
EXPECTED_PARAGRAPHS = 15


def _set_run_east_asia(run, name: str) -> None:
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = parse_xml(f'<w:rFonts {nsdecls("w")}/>')
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:eastAsia"), name)


def _set_style_east_asia(style, name: str) -> None:
    rPr = style.element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = parse_xml(f'<w:rFonts {nsdecls("w")}/>')
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:eastAsia"), name)


def build_sample() -> dict:
    """Create the fixture .docx (and its picture) under ``tests/out/read``."""
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    FIXTURE_DIR.mkdir(parents=True, exist_ok=True)
    if SAMPLE_PATH.exists():
        SAMPLE_PATH.unlink()
    PILImage.new("RGB", (200, 100), (30, 100, 200)).save(PICTURE_PATH)

    document = Document()
    core = document.core_properties
    core.title = "测试标题"
    core.subject = "测试主题"
    core.author = "测试作者"
    core.keywords = "测试,关键词"
    core.comments = "测试备注"
    core.category = "测试分类"
    core.last_modified_by = "测试保存者"

    # --- custom paragraph + character styles -------------------------------
    custom = document.styles.add_style("测试样式", WD_STYLE_TYPE.PARAGRAPH)
    custom.base_style = document.styles["Normal"]
    custom.font.name = "Arial"
    custom.font.size = Pt(16)
    custom.font.bold = True
    custom.font.color.rgb = RGBColor(0x11, 0x22, 0x33)
    _set_style_east_asia(custom, "宋体")
    custom.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    custom.paragraph_format.space_before = Pt(6)
    custom.paragraph_format.space_after = Pt(3)
    custom.paragraph_format.first_line_indent = Cm(0.74)
    custom.paragraph_format.left_indent = Cm(1.5)
    custom.paragraph_format.line_spacing = 1.5

    emphasis = document.styles.add_style("重点", WD_STYLE_TYPE.CHARACTER)
    emphasis.font.bold = True
    emphasis.font.color.rgb = RGBColor(0x00, 0x66, 0xCC)

    # --- headings ----------------------------------------------------------
    document.add_heading("中文标题", level=1)  # 0
    document.add_heading("子标题", level=2)  # 1
    custom_outline = document.add_paragraph("自定义大纲段落")  # 2
    custom_outline._p.get_or_add_pPr().append(
        parse_xml(f'<w:outlineLvl {nsdecls("w")} w:val="1"/>')
    )

    # --- explicit run formatting ------------------------------------------
    formatted = document.add_paragraph()  # 3
    run = formatted.add_run("加粗文字")
    run.bold = True
    run = formatted.add_run("红色文字")
    run.font.color.rgb = RGBColor(0xFF, 0x00, 0x00)
    run = formatted.add_run("大号文字")
    run.font.size = Pt(24)
    run = formatted.add_run("中文字体")
    run.font.name = "Arial"
    _set_run_east_asia(run, "宋体")
    run = formatted.add_run("上标文字")
    run.font.superscript = True
    run = formatted.add_run("下划线文字")
    run.underline = True
    run = formatted.add_run("删除线文字")
    run.font.strike = True
    run = formatted.add_run("强调样式")
    run.style = "重点"

    # --- tab preservation --------------------------------------------------
    tabbed = document.add_paragraph()  # 4
    tabbed.add_run("前").add_tab()
    tabbed.add_run("后")

    # --- page break before -------------------------------------------------
    page_break = document.add_paragraph("分页段落")  # 5
    page_break.paragraph_format.page_break_before = True

    # --- inline OMML fraction ---------------------------------------------
    formula = document.add_paragraph("分式：")  # 6
    formula._p.append(
        parse_xml(
            '<m:oMath xmlns:m="%s">'
            "<m:f><m:num><m:r><m:t>x</m:t></m:r></m:num>"
            "<m:den><m:r><m:t>y</m:t></m:r></m:den></m:f>"
            "</m:oMath>" % M_NS
        )
    )

    # --- picture -----------------------------------------------------------
    document.add_picture(str(PICTURE_PATH), width=Cm(4))  # 7

    # --- styled paragraph, bullet and a body field -------------------------
    document.add_paragraph("正文结束", style="测试样式")  # 8
    document.add_paragraph("项目一", style="List Bullet")  # 9
    field_paragraph = document.add_paragraph()  # 10
    add_page_number_text(field_paragraph, "当前页码：{page}")

    # A "TOC Heading"-like paragraph: outlineLvl 9 means body text in OOXML and
    # must not be reported as a heading / outline entry.  The first case exercises
    # the style-level value, the second an explicit paragraph-level value.
    document.add_paragraph("目录", style="TOC Heading")  # 11
    toc_paragraph = document.add_paragraph("目录二")  # 12
    toc_paragraph._p.get_or_add_pPr().append(
        parse_xml(f'<w:outlineLvl {nsdecls("w")} w:val="9"/>')
    )

    # --- 3x3 table with merges, header row and shading ---------------------
    table = document.add_table(rows=3, cols=3)
    table.style = "Table Grid"
    set_repeat_table_header(table.rows[0])
    merged_header = table.cell(0, 0).merge(table.cell(0, 1))
    merged_header.text = "合并标题"
    merged_header.paragraphs[0].runs[0].bold = True
    merged_header.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    table.cell(0, 2).text = "标题C"
    merged_column = table.cell(1, 2).merge(table.cell(2, 2))
    merged_column.text = "纵向合并"
    table.cell(1, 0).text = "A2"
    table.cell(1, 1).text = "B2"
    table.cell(2, 0).text = "A3"
    table.cell(2, 1).text = "B3"
    set_cell_shading(table.cell(0, 0), "#D9E2F3")

    # --- second (landscape) section ---------------------------------------
    second = document.add_section(WD_SECTION.NEW_PAGE)  # paragraph 11
    second.orientation = WD_ORIENT.LANDSCAPE
    second.page_width = Cm(29.7)
    second.page_height = Cm(21.0)
    second.left_margin = Cm(3.0)
    second.right_margin = Cm(2.0)
    document.add_paragraph("第二节内容")  # 12

    # --- header / footer on the first section ------------------------------
    document.sections[0].header.paragraphs[0].text = "测试页眉"
    add_page_number_text(document.sections[0].footer.paragraphs[0], "第 {page} 页")

    document.save(str(SAMPLE_PATH))
    return {
        "paragraphs": len(document.paragraphs),
        "tables": len(document.tables),
        "sections": len(document.sections),
    }


def request(**overrides) -> dict:
    payload = {"baseDir": str(REPO_ROOT), "path": RELATIVE_SAMPLE}
    payload.update(overrides)
    return payload


class ReadDocumentTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        cls.fixture = build_sample()
        cls.result = read_document(request())
        cls.markdown = read_document(request(format="markdown"))
        cls.outline_mode = read_document(request(format="outline"))
        cls.text_mode = read_document(request(format="text"))

    # -- file / request handling -------------------------------------------
    def test_reads_json_by_default(self) -> None:
        self.assertTrue(self.result["ok"])
        self.assertEqual(Path(self.result["path"]), SAMPLE_PATH.resolve())
        self.assertEqual(self.result["bytes"], SAMPLE_PATH.stat().st_size)
        self.assertIs(self.result["truncated"], False)
        json.dumps(self.result, ensure_ascii=False)  # must be JSON serialisable

    def test_json_top_level_contract(self) -> None:
        required = {
            "ok",
            "path",
            "bytes",
            "stats",
            "properties",
            "sections",
            "styles",
            "outline",
            "paragraphs",
            "tables",
            "images",
            "formulaCount",
            "headers",
            "footers",
        }
        # 'styles' is only present with include.styles; everything else is default.
        self.assertNotIn("styles", self.result)
        self.assertTrue((required - {"styles"}) <= set(self.result))

    def test_missing_file_raises_engine_error(self) -> None:
        from common import EngineError

        with self.assertRaises(EngineError) as context:
            read_document(request(path="tests/out/read/does-not-exist.docx"))
        self.assertEqual(context.exception.code, "FILE_NOT_FOUND")

    def test_non_docx_file_raises_engine_error(self) -> None:
        from common import EngineError

        text_path = OUT_DIR / "not-a-document.txt"
        text_path.write_text("这不是 Word 文档", encoding="utf-8")
        with self.assertRaises(EngineError) as context:
            read_document(
                request(path=str(text_path.relative_to(REPO_ROOT)).replace("\\", "/"))
            )
        self.assertEqual(context.exception.code, "NOT_DOCX")

    def test_broken_docx_raises_engine_error(self) -> None:
        from common import EngineError

        broken = OUT_DIR / "broken.docx"
        broken.write_bytes(b"this is not a zip package")
        with self.assertRaises(EngineError) as context:
            read_document(
                request(path=str(broken.relative_to(REPO_ROOT)).replace("\\", "/"))
            )
        self.assertEqual(context.exception.code, "NOT_DOCX")

    def test_unknown_format_raises_engine_error(self) -> None:
        from common import EngineError

        with self.assertRaises(EngineError) as context:
            read_document(request(format="html"))
        self.assertEqual(context.exception.code, "BAD_FORMAT")

    # -- stats --------------------------------------------------------------
    def test_stats(self) -> None:
        stats = self.result["stats"]
        self.assertEqual(stats["paragraphs"], EXPECTED_PARAGRAPHS)
        self.assertEqual(stats["paragraphs"], self.fixture["paragraphs"])
        self.assertEqual(stats["tables"], 1)
        self.assertEqual(stats["tables"], self.fixture["tables"])
        self.assertGreater(stats["words"], 10)
        self.assertGreater(stats["characters"], 50)
        app_properties = docx_app_properties(SAMPLE_PATH)
        if "pages" in app_properties:
            self.assertEqual(stats["pageCount"], app_properties["pages"])
        else:
            self.assertNotIn("pageCount", stats)

    # -- paragraph indexes / styles / outline ------------------------------
    def test_outline_and_paragraph_indexes(self) -> None:
        outline = self.result["outline"]
        self.assertEqual(
            outline,
            [
                {"level": 1, "text": "中文标题", "paragraph": P_HEADING_ONE},
                {"level": 2, "text": "子标题", "paragraph": P_HEADING_TWO},
                {
                    "level": 2,
                    "text": "自定义大纲段落",
                    "paragraph": P_CUSTOM_OUTLINE,
                },
            ],
        )
        paragraphs = self.result["paragraphs"]
        self.assertEqual(len(paragraphs), EXPECTED_PARAGRAPHS)
        for index, paragraph in enumerate(paragraphs):
            self.assertEqual(paragraph["index"], index)
        self.assertEqual(paragraphs[P_HEADING_ONE]["style"], "Heading 1")
        self.assertEqual(paragraphs[P_HEADING_ONE]["outlineLevel"], 1)
        self.assertEqual(paragraphs[P_HEADING_TWO]["style"], "Heading 2")
        self.assertEqual(paragraphs[P_HEADING_TWO]["outlineLevel"], 2)
        self.assertEqual(paragraphs[P_CUSTOM_OUTLINE]["style"], "Normal")
        self.assertEqual(paragraphs[P_CUSTOM_OUTLINE]["outlineLevel"], 2)
        self.assertEqual(paragraphs[P_STYLED]["style"], "测试样式")
        self.assertEqual(paragraphs[P_LIST]["style"], "List Bullet")
        # outlineLvl=9 is OOXML "body text": no outlineLevel, not in outline[].
        self.assertEqual(paragraphs[P_TOC]["text"], "目录")
        self.assertNotIn("outlineLevel", paragraphs[P_TOC])
        self.assertNotIn("目录", [entry["text"] for entry in outline])
        self.assertLessEqual(max(entry["level"] for entry in outline), 8)

    def test_paragraph_text_and_flags(self) -> None:
        paragraphs = self.result["paragraphs"]
        self.assertEqual(paragraphs[P_HEADING_ONE]["text"], "中文标题")
        self.assertEqual(paragraphs[P_TAB]["text"], "前\t后")
        self.assertIn("加粗文字", paragraphs[P_FORMATTED]["text"])
        self.assertIn("强调样式", paragraphs[P_FORMATTED]["text"])
        self.assertIs(paragraphs[P_PAGE_BREAK]["pageBreakBefore"], True)
        self.assertIs(paragraphs[P_FORMULA]["hasMath"], True)
        self.assertIn("xy", paragraphs[P_FORMULA]["text"])
        self.assertIs(paragraphs[P_IMAGE]["hasImage"], True)
        self.assertEqual(paragraphs[P_FIELD]["text"], "当前页码：1")
        self.assertNotIn("hasMath", paragraphs[P_HEADING_ONE])
        self.assertNotIn("pageBreakBefore", paragraphs[P_STYLED])
        self.assertEqual(paragraphs[P_SECTION_BREAK]["text"], "")
        self.assertEqual(paragraphs[P_SECOND_SECTION]["text"], "第二节内容")

    def test_runs_explicit_formatting_only(self) -> None:
        runs = self.result["paragraphs"][P_FORMATTED]["runs"]
        self.assertEqual(len(runs), 8)
        self.assertEqual(runs[0], {"text": "加粗文字", "bold": True})
        self.assertEqual(runs[1], {"text": "红色文字", "color": "#FF0000"})
        self.assertEqual(runs[2], {"text": "大号文字", "sizePt": 24.0})
        self.assertEqual(
            runs[3],
            {"text": "中文字体", "font": "Arial", "fontEastAsia": "宋体"},
        )
        self.assertEqual(runs[4], {"text": "上标文字", "superscript": True})
        self.assertEqual(runs[5], {"text": "下划线文字", "underline": True})
        self.assertEqual(runs[6], {"text": "删除线文字", "strike": True})
        # A character style is not an explicit run property.
        self.assertEqual(runs[7], {"text": "强调样式"})

    def test_include_flags(self) -> None:
        stripped = read_document(
            request(
                include={
                    "runs": False,
                    "styles": False,
                    "headersFooters": False,
                    "properties": False,
                }
            )
        )
        self.assertNotIn("properties", stripped)
        self.assertNotIn("styles", stripped)
        self.assertNotIn("headers", stripped)
        self.assertNotIn("footers", stripped)
        self.assertTrue(all("runs" not in p for p in stripped["paragraphs"]))

    # -- tables -------------------------------------------------------------
    def test_table_merge_and_decoration(self) -> None:
        tables = self.result["tables"]
        self.assertEqual(len(tables), 1)
        table = tables[0]
        self.assertEqual(table["index"], 0)
        self.assertEqual(table["rows"], 3)
        self.assertEqual(table["columns"], 3)
        self.assertEqual(table["style"], "Table Grid")
        self.assertIs(table["headerRow"], True)

        cells = table["cells"]
        self.assertEqual(len(cells), 3)
        # Row 0: horizontal merge collapsed into one cell with colspan=2.
        self.assertEqual(len(cells[0]), 2)
        header_cell = cells[0][0]
        self.assertEqual(header_cell["text"], "合并标题")
        self.assertEqual(header_cell["colspan"], 2)
        self.assertEqual(header_cell["shading"], "#D9E2F3")
        self.assertEqual(header_cell["verticalAlign"], "center")
        self.assertIs(header_cell["bold"], True)
        self.assertEqual(cells[0][1]["text"], "标题C")
        self.assertNotIn("colspan", cells[0][1])
        self.assertNotIn("rowspan", header_cell)
        self.assertNotIn("rowspan", cells[0][1])
        # Row 1: vertical merge reported as rowspan; row 2 omits the continuation.
        self.assertEqual([cell["text"] for cell in cells[1]], ["A2", "B2", "纵向合并"])
        self.assertEqual(cells[1][2]["rowspan"], 2)
        self.assertEqual([cell["text"] for cell in cells[2]], ["A3", "B3"])
        self.assertNotIn("纵向合并", [cell["text"] for cell in cells[2]])
        # ``rowspan`` only ever appears on the merged cell's starting row.
        for row in cells:
            for cell in row:
                if "rowspan" in cell:
                    self.assertGreaterEqual(cell["rowspan"], 2)
        self.assertFalse(any("rowspan" in cell for cell in cells[2]))

    # -- images / formulas --------------------------------------------------
    def test_images(self) -> None:
        images = self.result["images"]
        self.assertEqual(len(images), 1)
        image = images[0]
        self.assertEqual(image["index"], 0)
        self.assertEqual(image["paragraph"], P_IMAGE)
        self.assertEqual(image["widthCm"], 4.0)
        self.assertEqual(image["heightCm"], 2.0)
        self.assertTrue(image["filename"].endswith(".png"))
        self.assertIn("image", image["filename"].lower())

    def test_formula_count(self) -> None:
        self.assertEqual(self.result["formulaCount"], 1)

    # -- sections -----------------------------------------------------------
    def test_sections(self) -> None:
        sections = self.result["sections"]
        self.assertEqual(len(sections), 2)
        first, second = sections
        self.assertEqual(first["index"], 0)
        self.assertEqual(second["index"], 1)
        self.assertEqual(first["orientation"], "portrait")
        self.assertEqual(second["orientation"], "landscape")
        self.assertEqual(second["pageWidthCm"], 29.7)
        self.assertEqual(second["pageHeightCm"], 21.0)
        self.assertNotEqual(first["pageWidthCm"], second["pageWidthCm"])
        self.assertEqual(second["marginsCm"]["left"], 3.0)
        self.assertEqual(second["marginsCm"]["right"], 2.0)
        self.assertNotEqual(
            first["marginsCm"]["left"], second["marginsCm"]["left"]
        )
        for section in sections:
            self.assertEqual(section["columns"]["count"], 1)
            self.assertEqual(section["startType"], "newPage")
            self.assertEqual(
                set(section["marginsCm"]),
                {"top", "right", "bottom", "left", "header", "footer", "gutter"},
            )

    # -- headers / footers --------------------------------------------------
    def test_headers(self) -> None:
        headers = self.result["headers"]
        self.assertEqual(len(headers), 6)  # 2 sections x (default, first, even)
        defined = [entry for entry in headers if not entry.get("linked")]
        self.assertEqual(len(defined), 1)
        header = defined[0]
        self.assertEqual(header["section"], 0)
        self.assertEqual(header["type"], "default")
        self.assertEqual(header["paragraphs"][0]["text"], "测试页眉")
        self.assertEqual(header["paragraphs"][0]["style"], "Header")
        inherited = [
            entry
            for entry in headers
            if entry["section"] == 1 and entry["type"] == "default"
        ][0]
        self.assertIs(inherited["linked"], True)
        self.assertNotIn("paragraphs", inherited)

    def test_footers(self) -> None:
        footers = self.result["footers"]
        self.assertEqual(len(footers), 6)
        defined = [entry for entry in footers if not entry.get("linked")]
        self.assertEqual(len(defined), 1)
        footer = defined[0]
        self.assertEqual(footer["type"], "default")
        self.assertIs(footer["hasPageFields"], True)
        self.assertIn("第", footer["paragraphs"][0]["text"])
        inherited = [
            entry
            for entry in footers
            if entry["section"] == 1 and entry["type"] == "default"
        ][0]
        self.assertIs(inherited["linked"], True)

    # -- properties / styles ------------------------------------------------
    def test_properties(self) -> None:
        properties = self.result["properties"]
        self.assertEqual(
            set(properties),
            {
                "title",
                "subject",
                "author",
                "keywords",
                "comments",
                "category",
                "lastModifiedBy",
                "created",
                "modified",
            },
        )
        self.assertEqual(properties["title"], "测试标题")
        self.assertEqual(properties["subject"], "测试主题")
        self.assertEqual(properties["author"], "测试作者")
        self.assertEqual(properties["keywords"], "测试,关键词")
        self.assertEqual(properties["comments"], "测试备注")
        self.assertEqual(properties["category"], "测试分类")
        self.assertEqual(properties["lastModifiedBy"], "测试保存者")
        self.assertTrue(
            properties["created"] is None or isinstance(properties["created"], str)
        )

    def test_styles(self) -> None:
        styled = read_document(request(include={"styles": True}))
        styles = styled["styles"]
        custom = styles["测试样式"]
        self.assertEqual(custom["type"], "paragraph")
        self.assertEqual(custom["basedOn"], "Normal")
        # python-docx reports the style itself when no explicit w:next exists;
        # only an explicit next style is reported.
        self.assertNotIn("next", custom)
        self.assertEqual(custom["font"]["latin"], "Arial")
        self.assertEqual(custom["font"]["eastAsia"], "宋体")
        self.assertEqual(custom["font"]["sizePt"], 16.0)
        self.assertIs(custom["font"]["bold"], True)
        self.assertEqual(custom["font"]["color"], "#112233")
        self.assertEqual(custom["paragraph"]["align"], "center")
        self.assertEqual(custom["paragraph"]["lineSpacing"], 1.5)
        self.assertEqual(custom["paragraph"]["spaceBeforePt"], 6.0)
        self.assertEqual(custom["paragraph"]["spaceAfterPt"], 3.0)
        self.assertEqual(custom["paragraph"]["firstLineIndentCm"], 0.74)
        self.assertEqual(custom["paragraph"]["leftIndentCm"], 1.5)
        self.assertEqual(styles["Heading 1"]["type"], "paragraph")
        self.assertEqual(styles["Heading 1"]["paragraph"]["outlineLevel"], 1)
        self.assertEqual(styles["重点"]["type"], "character")
        self.assertIs(styles["重点"]["font"]["bold"], True)
        self.assertEqual(styles["重点"]["font"]["color"], "#0066CC")
        self.assertEqual(styles["Table Grid"]["type"], "table")

    # -- other representations ---------------------------------------------
    def test_markdown(self) -> None:
        markdown = self.markdown
        self.assertEqual(markdown["format"], "markdown")
        self.assertIs(markdown["truncated"], False)
        content = markdown["content"]
        self.assertIn("# 中文标题", content)
        self.assertIn("## 子标题", content)
        self.assertIn("## 自定义大纲段落", content)
        self.assertNotIn("# 目录", content)  # outlineLvl 9 is body text
        self.assertIn("| 合并标题", content)
        self.assertIn("| --- | --- | --- |", content)
        self.assertIn("A2 | B2 | 纵向合并", content)
        self.assertIn("![image](", content)
        self.assertTrue("image1.png" in content or "sample-picture" in content)
        self.assertIn("$xy$", content)
        self.assertIn("- 项目一", content)
        self.assertIn("当前页码：1", content)
        self.assertIn("<!-- header (section 0): 测试页眉 -->", content)

    def test_structured_text_formats_contract(self) -> None:
        """The plugin relies on ``format`` plus a string ``content``."""
        for result, expected_format in (
            (self.markdown, "markdown"),
            (self.outline_mode, "outline"),
            (self.text_mode, "text"),
        ):
            self.assertEqual(
                set(result), {"ok", "format", "path", "content", "truncated"}
            )
            self.assertIs(result["ok"], True)
            self.assertEqual(result["format"], expected_format)
            self.assertIsInstance(result["content"], str)
            self.assertIsInstance(result["truncated"], bool)
            self.assertTrue(Path(result["path"]).is_absolute())

    def test_markdown_truncation(self) -> None:
        truncated = read_document(request(format="markdown", maxChars=200))
        self.assertIs(truncated["truncated"], True)
        self.assertLessEqual(len(truncated["content"]), 200)
        full = self.markdown["content"]
        self.assertGreater(len(full), 200)
        self.assertTrue(full.startswith(truncated["content"]))

    def test_outline_mode(self) -> None:
        content = self.outline_mode["content"]
        self.assertEqual(self.outline_mode["format"], "outline")
        self.assertIn("# 中文标题 [p:0]", content)
        self.assertIn("## 子标题 [p:1]", content)
        self.assertIn("## 自定义大纲段落 [p:2]", content)
        self.assertNotIn("正文结束", content)
        self.assertNotIn("目录", content)
        self.assertIs(self.outline_mode["truncated"], False)

    def test_text_mode(self) -> None:
        content = self.text_mode["content"]
        self.assertEqual(self.text_mode["format"], "text")
        self.assertTrue(content.startswith("中文标题"))
        self.assertNotIn("# 中文标题", content)
        self.assertIn("A2 | B2 | 纵向合并", content)
        self.assertIn("当前页码：1", content)
        self.assertIn("目录", content)
        self.assertIn("\n\n", content)

    # -- CLI integration ----------------------------------------------------
    def test_cli_read(self) -> None:
        env = dict(os.environ)
        env["PYTHONUTF8"] = "1"
        env["PYTHONIOENCODING"] = "utf-8"
        completed = subprocess.run(
            [sys.executable, str(ENGINE_DIR / "word_engine.py"), "read"],
            input=json.dumps(request(), ensure_ascii=False),
            capture_output=True,
            text=True,
            encoding="utf-8",
            cwd=str(REPO_ROOT),
            env=env,
            timeout=120,
        )
        self.assertEqual(completed.returncode, 0, completed.stderr)
        payload = json.loads(completed.stdout)
        self.assertTrue(payload["ok"])
        self.assertEqual(len(payload["paragraphs"]), EXPECTED_PARAGRAPHS)

    def test_cli_read_missing_file(self) -> None:
        env = dict(os.environ)
        env["PYTHONUTF8"] = "1"
        env["PYTHONIOENCODING"] = "utf-8"
        completed = subprocess.run(
            [sys.executable, str(ENGINE_DIR / "word_engine.py"), "read"],
            input=json.dumps(request(path="tests/out/read/nope.docx")),
            capture_output=True,
            text=True,
            encoding="utf-8",
            cwd=str(REPO_ROOT),
            env=env,
            timeout=120,
        )
        self.assertNotEqual(completed.returncode, 0)
        payload = json.loads(completed.stdout)
        self.assertIs(payload["ok"], False)
        self.assertEqual(payload["error"]["code"], "FILE_NOT_FOUND")


if __name__ == "__main__":
    unittest.main(verbosity=2)
