"""Word Forge document creation engine.

Builds a new .docx from a declarative JSON specification: theme, page setup,
styles, headers/footers, and a body of typed blocks (paragraph, heading, list,
table, image, formula, TOC, section, ...).  The same block builders are reused
by :mod:`edit` to insert content into an existing document.
"""

from __future__ import annotations

import copy
import datetime
import re
from pathlib import Path
from typing import Any

from docx import Document
from docx.enum.section import WD_SECTION_START
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Emu, Pt

from common import (
    ALIGN,
    EngineError,
    M_NS,
    apply_paragraph_format,
    apply_run_format,
    apply_style_spec,
    add_field,
    add_page_number_text,
    add_rich_text,
    ensure_style,
    image_dimensions,
    insert_ordered,
    parse_color,
    parse_font_size,
    parse_length,
    resolve_path,
    set_cell_margins,
    set_cell_shading,
    set_document_properties,
    set_repeat_table_header,
    set_row_cant_split,
    set_row_height,
    set_table_alignment,
    set_table_borders,
    set_table_cell_margins,
    set_table_layout_fixed,
    set_table_width,
    set_update_fields,
    PPR_ORDER,
    SECTPR_ORDER,
    color_hex,
)

#: Standard page sizes in centimetres (portrait).
PAGE_SIZES = {
    "a4": (21.0, 29.7),
    "a3": (29.7, 42.0),
    "a5": (14.8, 21.0),
    "b5": (17.6, 25.0),
    "letter": (21.59, 27.94),
    "legal": (21.59, 35.56),
    "16k": (18.4, 26.0),
}

BLOCK_ALIASES = {
    "paragraph": "paragraph", "p": "paragraph", "text": "paragraph", "body": "paragraph",
    "heading": "heading", "head": "heading", "h": "heading",
    "title": "title", "subtitle": "subtitle",
    "list": "list", "bullets": "list", "bullet": "list", "numbered": "list", "ol": "list", "ul": "list",
    "table": "table", "grid": "table",
    "image": "image", "picture": "image", "photo": "image", "figure": "image",
    "formula": "formula", "equation": "formula", "math": "formula",
    "toc": "toc", "contents": "toc",
    "pagebreak": "pageBreak", "page_break": "pageBreak", "page-break": "pageBreak", "break": "pageBreak",
    "section": "section", "sectionbreak": "section", "section_break": "section",
    "spacer": "spacer", "space": "spacer", "blank": "spacer",
    "hr": "hr", "divider": "hr", "rule": "hr", "line": "hr",
    "quote": "quote", "blockquote": "quote",
    "caption": "caption",
}

# ---------------------------------------------------------------------------
# Themes
# ---------------------------------------------------------------------------

CHINESE_FONTS = {"latin": "Times New Roman", "eastAsia": "宋体"}
SANS_FONTS = {"latin": "Arial", "eastAsia": "黑体"}
YAHEI_FONTS = {"latin": "Calibri", "eastAsia": "微软雅黑"}
DENGXIAN_FONTS = {"latin": "Calibri", "eastAsia": "等线"}

THEMES: dict[str, dict[str, Any]] = {
    "chinese-report": {
        "label": "中文正式报告（宋体正文、黑体标题、首行缩进两字符）",
        "page": {
            "size": "A4",
            "margins": {"top": 2.54, "right": 3.18, "bottom": 2.54, "left": 3.18, "header": 1.5, "footer": 1.75},
            "columns": {"count": 1},
        },
        "body": {
            "font": CHINESE_FONTS, "size": 12, "lineSpacing": 1.5,
            "spaceBefore": 0, "spaceAfter": 3, "firstLineChars": 2, "align": "justify",
        },
        "title": {
            "font": SANS_FONTS, "size": 26, "bold": True, "color": "#1F3864",
            "align": "center", "spaceBefore": 0, "spaceAfter": 12,
        },
        "subtitle": {
            "font": SANS_FONTS, "size": 14, "color": "#595959",
            "align": "center", "spaceBefore": 0, "spaceAfter": 18,
        },
        "headings": {
            1: {"font": SANS_FONTS, "size": 16, "bold": True, "color": "#1F3864",
                "spaceBefore": 18, "spaceAfter": 10, "align": "left"},
            2: {"font": SANS_FONTS, "size": 14, "bold": True, "color": "#2E5496",
                "spaceBefore": 12, "spaceAfter": 6, "align": "left"},
            3: {"font": SANS_FONTS, "size": 12, "bold": True, "color": "#333333",
                "spaceBefore": 10, "spaceAfter": 4, "align": "left"},
            4: {"font": SANS_FONTS, "size": 12, "bold": True, "color": "#333333",
                "spaceBefore": 8, "spaceAfter": 3, "align": "left"},
        },
        "caption": {
            "font": CHINESE_FONTS, "size": 10.5, "color": "#595959",
            "align": "center", "spaceBefore": 3, "spaceAfter": 3, "lineSpacing": 1.0,
        },
        "quote": {
            "font": {"latin": "Times New Roman", "eastAsia": "楷体"}, "size": 11,
            "color": "#404040", "lineSpacing": 1.4,
            "indent": {"left": 0.75, "right": 0.75},
        },
        "table": {
            "font": CHINESE_FONTS, "size": 10.5, "lineSpacing": 1.0,
            "headerFont": SANS_FONTS, "headerFill": "#1F3864", "headerColor": "#FFFFFF",
            "headerBold": True, "borderColor": "#8EA9DB", "borderSize": 4,
            "zebraFill": "#F2F5FA", "padding": {"top": 0.05, "bottom": 0.05, "left": 0.15, "right": 0.15},
            "align": "center", "spaceAfter": 2,
        },
        "footer": {"text": "第 {page} 页 共 {pages} 页", "size": 9, "color": "#808080", "align": "center"},
        "header": None,
    },
    "academic": {
        "label": "学术论文（小四宋体、1.5 倍行距、居中页码）",
        "page": {
            "size": "A4",
            "margins": {"top": 2.54, "right": 2.54, "bottom": 2.54, "left": 3.17, "header": 1.5, "footer": 1.75},
            "columns": {"count": 1},
        },
        "body": {
            "font": CHINESE_FONTS, "size": 12, "lineSpacing": 1.5,
            "spaceBefore": 0, "spaceAfter": 3, "firstLineChars": 2, "align": "justify",
        },
        "title": {
            "font": SANS_FONTS, "size": 22, "bold": True, "color": "#000000",
            "align": "center", "spaceBefore": 0, "spaceAfter": 12,
        },
        "subtitle": {
            "font": CHINESE_FONTS, "size": 14, "color": "#595959",
            "align": "center", "spaceBefore": 0, "spaceAfter": 18,
        },
        "headings": {
            1: {"font": SANS_FONTS, "size": 16, "bold": True, "color": "#000000",
                "spaceBefore": 18, "spaceAfter": 10, "align": "left"},
            2: {"font": SANS_FONTS, "size": 14, "bold": True, "color": "#000000",
                "spaceBefore": 12, "spaceAfter": 6, "align": "left"},
            3: {"font": SANS_FONTS, "size": 12, "bold": True, "color": "#000000",
                "spaceBefore": 10, "spaceAfter": 4, "align": "left"},
            4: {"font": CHINESE_FONTS, "size": 12, "bold": True, "color": "#000000",
                "spaceBefore": 8, "spaceAfter": 3, "align": "left"},
        },
        "caption": {
            "font": CHINESE_FONTS, "size": 9, "color": "#000000",
            "align": "center", "spaceBefore": 3, "spaceAfter": 3, "lineSpacing": 1.0,
        },
        "quote": {
            "font": {"latin": "Times New Roman", "eastAsia": "楷体"}, "size": 11,
            "color": "#404040", "lineSpacing": 1.4,
            "indent": {"left": 0.75, "right": 0.75},
        },
        "table": {
            "font": CHINESE_FONTS, "size": 9, "lineSpacing": 1.0,
            "headerFont": SANS_FONTS, "headerFill": "#F2F2F2", "headerColor": "#000000",
            "headerBold": True, "borderColor": "#000000", "borderSize": 4,
            "zebraFill": None, "padding": {"top": 0.05, "bottom": 0.05, "left": 0.12, "right": 0.12},
            "align": "center", "spaceAfter": 2,
        },
        "footer": {"text": "{page}", "size": 10.5, "color": "#000000", "align": "center"},
        "header": None,
    },
    "business": {
        "label": "商务方案（微软雅黑、无首行缩进、深蓝强调色）",
        "page": {
            "size": "A4",
            "margins": {"top": 2.2, "right": 2.2, "bottom": 2.2, "left": 2.2, "header": 1.4, "footer": 1.4},
            "columns": {"count": 1},
        },
        "body": {
            "font": YAHEI_FONTS, "size": 10.5, "lineSpacing": 1.4,
            "spaceBefore": 0, "spaceAfter": 6, "align": "justify",
        },
        "title": {
            "font": YAHEI_FONTS, "size": 28, "bold": True, "color": "#1F4E79",
            "align": "left", "spaceBefore": 0, "spaceAfter": 8,
        },
        "subtitle": {
            "font": YAHEI_FONTS, "size": 12, "color": "#7F7F7F",
            "align": "left", "spaceBefore": 0, "spaceAfter": 18,
        },
        "headings": {
            1: {"font": YAHEI_FONTS, "size": 18, "bold": True, "color": "#1F4E79",
                "spaceBefore": 20, "spaceAfter": 10, "align": "left",
                "borders": {"bottom": {"style": "single", "size": 8, "color": "#1F4E79", "space": 4}}},
            2: {"font": YAHEI_FONTS, "size": 14, "bold": True, "color": "#2E75B6",
                "spaceBefore": 14, "spaceAfter": 6, "align": "left"},
            3: {"font": YAHEI_FONTS, "size": 12, "bold": True, "color": "#404040",
                "spaceBefore": 10, "spaceAfter": 4, "align": "left"},
            4: {"font": YAHEI_FONTS, "size": 11, "bold": True, "color": "#404040",
                "spaceBefore": 8, "spaceAfter": 3, "align": "left"},
        },
        "caption": {
            "font": YAHEI_FONTS, "size": 9.5, "color": "#7F7F7F",
            "align": "left", "spaceBefore": 2, "spaceAfter": 6, "lineSpacing": 1.0,
        },
        "quote": {
            "font": YAHEI_FONTS, "size": 10.5, "color": "#404040", "lineSpacing": 1.4,
            "indent": {"left": 0.75, "right": 0.75},
        },
        "table": {
            "font": YAHEI_FONTS, "size": 10, "lineSpacing": 1.0,
            "headerFont": YAHEI_FONTS, "headerFill": "#1F4E79", "headerColor": "#FFFFFF",
            "headerBold": True, "borderColor": "#BFBFBF", "borderSize": 4,
            "zebraFill": "#DEEBF7", "padding": {"top": 0.08, "bottom": 0.08, "left": 0.18, "right": 0.18},
            "align": "center", "spaceAfter": 2,
        },
        "footer": {"text": "{page}", "size": 9, "color": "#7F7F7F", "align": "right"},
        "header": None,
    },
    "minimal": {
        "label": "极简（等线、紧凑、黑白）",
        "page": {
            "size": "A4",
            "margins": {"top": 2.2, "right": 2.2, "bottom": 2.2, "left": 2.2, "header": 1.25, "footer": 1.25},
            "columns": {"count": 1},
        },
        "body": {
            "font": DENGXIAN_FONTS, "size": 11, "lineSpacing": 1.4,
            "spaceBefore": 0, "spaceAfter": 4, "align": "left",
        },
        "title": {
            "font": DENGXIAN_FONTS, "size": 24, "bold": True, "color": "#111111",
            "align": "left", "spaceBefore": 0, "spaceAfter": 10,
        },
        "subtitle": {
            "font": DENGXIAN_FONTS, "size": 12, "color": "#777777",
            "align": "left", "spaceBefore": 0, "spaceAfter": 16,
        },
        "headings": {
            1: {"font": DENGXIAN_FONTS, "size": 18, "bold": True, "color": "#111111",
                "spaceBefore": 18, "spaceAfter": 8, "align": "left"},
            2: {"font": DENGXIAN_FONTS, "size": 14, "bold": True, "color": "#111111",
                "spaceBefore": 12, "spaceAfter": 6, "align": "left"},
            3: {"font": DENGXIAN_FONTS, "size": 12, "bold": True, "color": "#111111",
                "spaceBefore": 10, "spaceAfter": 4, "align": "left"},
            4: {"font": DENGXIAN_FONTS, "size": 11, "bold": True, "color": "#111111",
                "spaceBefore": 8, "spaceAfter": 3, "align": "left"},
        },
        "caption": {
            "font": DENGXIAN_FONTS, "size": 9, "color": "#777777",
            "align": "left", "spaceBefore": 2, "spaceAfter": 4, "lineSpacing": 1.0,
        },
        "quote": {
            "font": DENGXIAN_FONTS, "size": 11, "color": "#555555", "lineSpacing": 1.3,
            "indent": {"left": 0.75, "right": 0.75},
        },
        "table": {
            "font": DENGXIAN_FONTS, "size": 9.5, "lineSpacing": 1.0,
            "headerFont": DENGXIAN_FONTS, "headerFill": "#F2F2F2", "headerColor": "#111111",
            "headerBold": True, "borderColor": "#BFBFBF", "borderSize": 4,
            "zebraFill": None, "padding": {"top": 0.05, "bottom": 0.05, "left": 0.12, "right": 0.12},
            "align": "center", "spaceAfter": 2,
        },
        "footer": {"text": "{page}", "size": 9, "color": "#777777", "align": "center"},
        "header": None,
    },
}

DEFAULT_THEME = "chinese-report"


def merge(base: Any, override: Any) -> Any:
    """Deep merge ``override`` into ``base`` (copies both)."""
    if isinstance(base, dict) and isinstance(override, dict):
        result = {key: copy.deepcopy(value) for key, value in base.items()}
        for key, value in override.items():
            result[key] = merge(result[key], value) if key in result else copy.deepcopy(value)
        return result
    return copy.deepcopy(override) if override is not None else copy.deepcopy(base)


def resolve_theme(theme_spec: Any) -> dict[str, Any]:
    """Resolve a theme name or object into a complete theme dictionary."""
    if theme_spec is None:
        theme_spec = DEFAULT_THEME
    if isinstance(theme_spec, str):
        if theme_spec not in THEMES:
            available = ", ".join(THEMES)
            raise EngineError(
                f"unknown theme {theme_spec!r}; available themes: {available}, or pass a theme object",
                "BAD_THEME",
            )
        return copy.deepcopy(THEMES[theme_spec])
    if isinstance(theme_spec, dict):
        base_name = theme_spec.get("base", DEFAULT_THEME)
        base = resolve_theme(base_name)
        return merge(base, theme_spec)
    raise EngineError("theme must be a theme name or an object", "BAD_THEME")


def theme_style_specs(theme: dict[str, Any]) -> dict[str, dict[str, Any]]:
    """Derive the document style specifications from a resolved theme."""
    body = theme.get("body") or {}
    specs: dict[str, dict[str, Any]] = {
        "Normal": {
            "font": body.get("font"),
            "size": body.get("size", 12),
            "color": body.get("color"),
            "format": {
                "lineSpacing": body.get("lineSpacing", 1.5),
                "spaceBefore": body.get("spaceBefore", 0),
                "spaceAfter": body.get("spaceAfter", 3),
                "align": body.get("align", "justify"),
                "widowControl": True,
            },
        }
    }
    title = theme.get("title") or {}
    if title:
        specs["Title"] = {
            "font": title.get("font"), "size": title.get("size", 26),
            "bold": title.get("bold", True), "color": title.get("color"),
            "eastAsiaFont": (title.get("font") or {}).get("eastAsia"),
            "format": {
                "align": title.get("align", "center"),
                "spaceBefore": title.get("spaceBefore", 0),
                "spaceAfter": title.get("spaceAfter", 12),
                "outline": 0, "keepNext": True, "lineSpacing": 1.2,
            },
        }
    subtitle = theme.get("subtitle") or {}
    if subtitle:
        specs["Subtitle"] = {
            "font": subtitle.get("font"), "size": subtitle.get("size", 14),
            "color": subtitle.get("color"), "bold": subtitle.get("bold", False),
            "format": {
                "align": subtitle.get("align", "center"),
                "spaceBefore": subtitle.get("spaceBefore", 0),
                "spaceAfter": subtitle.get("spaceAfter", 18),
                "outline": 0,
            },
        }
    heading_colors = ["#1F3864", "#2E5496", "#333333", "#333333", "#333333", "#333333", "#333333", "#333333", "#333333"]
    for level in range(1, 10):
        spec = (theme.get("headings") or {}).get(level) or {}
        fallback_size = max(12, 18 - level)
        specs[f"Heading {level}"] = {
            "font": spec.get("font", SANS_FONTS),
            "size": spec.get("size", fallback_size),
            "bold": spec.get("bold", True),
            "italic": spec.get("italic", False),
            "color": spec.get("color", heading_colors[level - 1]),
            "format": {
                "align": spec.get("align", "left"),
                "spaceBefore": spec.get("spaceBefore", 18 if level == 1 else 12),
                "spaceAfter": spec.get("spaceAfter", 10 if level == 1 else 6),
                "outline": level,
                "keepNext": spec.get("keepNext", True),
                "keepLines": True,
                "lineSpacing": 1.2,
            },
        }
        if spec.get("borders"):
            specs[f"Heading {level}"]["format"]["borders"] = spec["borders"]
    caption = theme.get("caption") or {}
    if caption:
        specs["Caption"] = {
            "font": caption.get("font"), "size": caption.get("size", 10.5),
            "color": caption.get("color"), "italic": caption.get("italic", False),
            "format": {
                "align": caption.get("align", "center"),
                "spaceBefore": caption.get("spaceBefore", 3),
                "spaceAfter": caption.get("spaceAfter", 3),
                "lineSpacing": caption.get("lineSpacing", 1.0),
                "outline": 0, "keepNext": False,
            },
        }
    quote = theme.get("quote") or {}
    if quote:
        specs["Quote"] = {
            "font": quote.get("font"), "size": quote.get("size", 11),
            "color": quote.get("color"),
            "format": {
                "indent": quote.get("indent", {"left": 0.75, "right": 0.75}),
                "lineSpacing": quote.get("lineSpacing", 1.4),
                "spaceBefore": quote.get("spaceBefore", 4),
                "spaceAfter": quote.get("spaceAfter", 4),
                "align": quote.get("align", "left"),
                "outline": 0,
            },
        }
    specs["TOC Heading"] = {
        "font": SANS_FONTS, "size": 18, "bold": True, "color": "#1F3864",
        "format": {"align": "center", "spaceBefore": 0, "spaceAfter": 16, "outline": 0},
    }
    specs["Header"] = {
        "font": body.get("font"), "size": 9, "color": "#808080",
        "format": {"align": "left", "lineSpacing": 1.0, "spaceAfter": 0},
    }
    specs["Footer"] = {
        "font": body.get("font"), "size": 9, "color": "#808080",
        "format": {"align": "center", "lineSpacing": 1.0, "spaceBefore": 0},
    }
    if theme.get("header"):
        header = theme["header"]
        specs["Header"]["size"] = header.get("size", 9)
        specs["Header"]["color"] = header.get("color")
        if header.get("font"):
            specs["Header"]["font"] = header["font"]
        specs["Header"]["format"]["align"] = header.get("align", "left")
    if theme.get("footer"):
        footer = theme["footer"]
        specs["Footer"]["size"] = footer.get("size", 9)
        specs["Footer"]["color"] = footer.get("color")
        if footer.get("font"):
            specs["Footer"]["font"] = footer["font"]
        specs["Footer"]["format"]["align"] = footer.get("align", "center")
    for name, spec in (theme.get("styles") or {}).items():
        specs[name] = merge(specs.get(name, {}), spec)
    return specs


def apply_theme_styles(document, theme: dict[str, Any], overrides: dict[str, Any] | None = None) -> None:
    """Create/refresh every theme-owned style, then apply document overrides."""
    specs = theme_style_specs(theme)
    if overrides:
        for name, spec in overrides.items():
            specs[name] = merge(specs.get(name, {}), spec)
    for name, spec in specs.items():
        style_type = WD_STYLE_TYPE.PARAGRAPH
        if str(name).lower() == "hyperlink":
            style_type = WD_STYLE_TYPE.CHARACTER
        elif spec.get("type") == "character":
            style_type = WD_STYLE_TYPE.CHARACTER
        elif spec.get("type") == "table":
            style_type = WD_STYLE_TYPE.TABLE
        style = ensure_style(document, name, style_type=style_type, base="Normal" if name != "Normal" else None)
        apply_style_spec(document, style, spec)
    # Character style used by hyperlink runs.
    hyperlink = ensure_style(document, "Hyperlink", style_type=WD_STYLE_TYPE.CHARACTER)
    apply_style_spec(document, hyperlink, {"color": "#0563C1", "underline": True, "font": theme.get("body", {}).get("font")})
    # Language defaults: Chinese proofing for East Asian text, English for Latin.
    normal = document.styles["Normal"]
    rPr = normal.element.get_or_add_rPr()
    lang = rPr.find(qn("w:lang"))
    if lang is None:
        lang = parse_xml(f'<w:lang {nsdecls("w")}/>')
        insert_ordered(rPr, lang, [
            "w:rStyle", "w:rFonts", "w:b", "w:bCs", "w:i", "w:iCs", "w:caps", "w:smallCaps",
            "w:strike", "w:dstrike", "w:outline", "w:shadow", "w:emboss", "w:imprint",
            "w:noProof", "w:snapToGrid", "w:vanish", "w:webHidden", "w:color", "w:spacing",
            "w:w", "w:kern", "w:position", "w:sz", "w:szCs", "w:highlight", "w:u", "w:effect",
            "w:bdr", "w:shd", "w:fitText", "w:vertAlign", "w:rtl", "w:cs", "w:em", "w:lang",
            "w:eastAsianLayout", "w:specVanish", "w:oMath",
        ])
    lang.set(qn("w:val"), "en-US")
    lang.set(qn("w:eastAsia"), "zh-CN")


def apply_page_spec(document, section, spec: dict[str, Any]) -> None:
    """Apply a Word Forge page object to one python-docx section."""
    if not spec:
        return
    size = spec.get("size", "A4")
    landscape = str(spec.get("orientation", "portrait")).lower() in ("landscape", "横向")
    if isinstance(size, str):
        key = size.strip().lower()
        if key not in PAGE_SIZES:
            raise EngineError(f"unknown page size {size!r}; use A4/A3/A5/B5/Letter/Legal/16K or width/height", "BAD_PAGE")
        width_cm, height_cm = PAGE_SIZES[key]
    elif isinstance(size, dict):
        width_cm = float(size["width"])
        height_cm = float(size["height"])
    elif isinstance(size, (list, tuple)) and len(size) == 2:
        width_cm, height_cm = float(size[0]), float(size[1])
    else:
        raise EngineError("page size must be a name or {width,height}", "BAD_PAGE")
    if landscape:
        width_cm, height_cm = max(width_cm, height_cm), min(width_cm, height_cm)
        width_px = Emu(int(round(width_cm * 360000)))
        height_px = Emu(int(round(height_cm * 360000)))
    else:
        width_px = Emu(int(round(min(width_cm, height_cm) * 360000)))
        height_px = Emu(int(round(max(width_cm, height_cm) * 360000)))
    section.page_width = width_px
    section.page_height = height_px
    section.orientation = 1 if landscape else 0  # 1 = landscape, 0 = portrait
    margins = spec.get("margins") or {}
    for key, attr in (
        ("top", "top_margin"), ("bottom", "bottom_margin"),
        ("left", "left_margin"), ("right", "right_margin"),
        ("header", "header_distance"), ("footer", "footer_distance"),
        ("gutter", "gutter"),
    ):
        if key in margins and margins[key] is not None:
            setattr(section, attr, parse_length(margins[key], default_unit="cm"))
    columns = spec.get("columns")
    if isinstance(columns, dict):
        count = int(columns.get("count", 1))
        space = parse_length(columns.get("space", 0.8), default_unit="cm")
        sectPr = section._sectPr
        existing = sectPr.find(qn("w:cols"))
        if existing is not None:
            sectPr.remove(existing)
        cols = parse_xml(f'<w:cols {nsdecls("w")} w:num="{count}" w:space="{int(space.emu / 635)}"/>')
        insert_ordered(sectPr, cols, SECTPR_ORDER)
    start = spec.get("startType")
    if start:
        mapping = {
            "newPage": WD_SECTION_START.NEW_PAGE, "new_page": WD_SECTION_START.NEW_PAGE,
            "continuous": WD_SECTION_START.CONTINUOUS, "evenPage": WD_SECTION_START.EVEN_PAGE,
            "oddPage": WD_SECTION_START.ODD_PAGE,
        }
        if str(start) in mapping:
            section.start_type = mapping[str(start)]
    page_number_start = spec.get("pageNumberStart")
    if page_number_start is not None:
        sectPr = section._sectPr
        pgNumType = sectPr.find(qn("w:pgNumType"))
        if pgNumType is None:
            pgNumType = parse_xml(f'<w:pgNumType {nsdecls("w")}/>')
            insert_ordered(sectPr, pgNumType, SECTPR_ORDER)
        pgNumType.set(qn("w:start"), str(int(page_number_start)))
    page_number_format = spec.get("pageNumberFormat")
    if page_number_format:
        sectPr = section._sectPr
        pgNumType = sectPr.find(qn("w:pgNumType"))
        if pgNumType is None:
            pgNumType = parse_xml(f'<w:pgNumType {nsdecls("w")}/>')
            insert_ordered(sectPr, pgNumType, SECTPR_ORDER)
        pgNumType.set(qn("w:fmt"), str(page_number_format))
    if "differentFirstPage" in spec:
        section.different_first_page_header_footer = bool(spec["differentFirstPage"])
    if "verticalAlign" in spec:
        sectPr = section._sectPr
        vAlign = sectPr.find(qn("w:vAlign"))
        if vAlign is None:
            vAlign = parse_xml(f'<w:vAlign {nsdecls("w")}/>')
            insert_ordered(sectPr, vAlign, SECTPR_ORDER)
        vAlign.set(qn("w:val"), str(spec["verticalAlign"]))


def _write_header_footer(container, spec: dict[str, Any] | None, *, paragraph_style: str) -> None:
    if spec is None:
        return
    if container.is_linked_to_previous:
        container.is_linked_to_previous = False
    paragraphs = container.paragraphs
    paragraph = paragraphs[0] if paragraphs else container.add_paragraph()
    for extra in list(paragraphs[1:]):
        extra._p.getparent().remove(extra._p)
    for child in list(paragraph._p):
        if child.tag != qn("w:pPr"):
            paragraph._p.remove(child)
    try:
        paragraph.style = paragraph_style
    except KeyError:
        pass
    fmt: dict[str, Any] = {
        "align": spec.get("align", "center"),
        "spaceBefore": spec.get("spaceBefore", 0),
        "spaceAfter": spec.get("spaceAfter", 0),
        "lineSpacing": 1.0,
    }
    if spec.get("borderBottom"):
        fmt["borders"] = {"bottom": spec["borderBottom"] if isinstance(spec["borderBottom"], dict) else {}}
    if spec.get("format"):
        fmt = merge(fmt, spec["format"])
    apply_paragraph_format(paragraph, fmt)
    base_run = {"size": spec.get("size", 9), "color": spec.get("color", "#808080")}
    if spec.get("font"):
        base_run["font"] = spec["font"]
    if spec.get("bold") is not None:
        base_run["bold"] = spec["bold"]
    text = spec.get("text")
    runs = spec.get("runs")
    if runs is not None:
        add_rich_text(paragraph, runs, base_run)
    elif text is not None:
        add_page_number_text(paragraph, str(text))
    # A tab-aligned header layout is intentionally out of scope; align covers the common cases.


def apply_header_footer(section, doc, header_spec: dict | None, footer_spec: dict | None) -> None:
    """Write default header/footer (and first-page variants) for one section."""
    if header_spec is not None:
        _write_header_footer(section.header, header_spec, paragraph_style="Header")
    if footer_spec is not None:
        _write_header_footer(section.footer, footer_spec, paragraph_style="Footer")
    first_header = (header_spec or {}).get("first") if isinstance(header_spec, dict) else None
    first_footer = (footer_spec or {}).get("first") if isinstance(footer_spec, dict) else None
    if first_header is not None or first_footer is not None:
        section.different_first_page_header_footer = True
        if first_header is not None:
            _write_header_footer(section.first_page_header, first_header, paragraph_style="Header")
        if first_footer is not None:
            _write_header_footer(section.first_page_footer, first_footer, paragraph_style="Footer")
    even_header = (header_spec or {}).get("even") if isinstance(header_spec, dict) else None
    even_footer = (footer_spec or {}).get("even") if isinstance(footer_spec, dict) else None
    if even_header is not None or even_footer is not None:
        settings = doc.settings.element
        if settings.find(qn("w:evenAndOddHeaders")) is None:
            settings.append(parse_xml(f'<w:evenAndOddHeaders {nsdecls("w")}/>'))
        if even_header is not None:
            _write_header_footer(section.even_page_header, even_header, paragraph_style="Header")
        if even_footer is not None:
            _write_header_footer(section.even_page_footer, even_footer, paragraph_style="Footer")


def content_width(section) -> Emu:
    """Usable width between the section margins."""
    return Emu(int(section.page_width) - int(section.left_margin) - int(section.right_margin))


def infer_theme(document) -> dict[str, Any]:
    """Build a theme from an existing document so inserted blocks inherit its look."""
    theme = copy.deepcopy(THEMES[DEFAULT_THEME])
    try:
        normal = document.styles["Normal"]
        if normal.font.size is not None:
            theme["body"]["size"] = round(normal.font.size.pt, 2)
        if normal.font.name:
            theme["body"]["font"]["latin"] = normal.font.name
        rFonts = normal.element.find(qn("w:rPr") + "/" + qn("w:rFonts"))
        if rFonts is None and normal.element.rPr is not None:
            rFonts = normal.element.rPr.find(qn("w:rFonts"))
        if rFonts is not None and rFonts.get(qn("w:eastAsia")):
            theme["body"]["font"]["eastAsia"] = rFonts.get(qn("w:eastAsia"))
        paragraph_format = normal.paragraph_format
        if paragraph_format.line_spacing is not None and isinstance(paragraph_format.line_spacing, float):
            theme["body"]["lineSpacing"] = paragraph_format.line_spacing
        if paragraph_format.space_after is not None:
            theme["body"]["spaceAfter"] = round(paragraph_format.space_after.pt, 2)
        if paragraph_format.alignment is not None:
            for name, value in ALIGN.items():
                if value == paragraph_format.alignment:
                    theme["body"]["align"] = name
                    break
    except KeyError:
        pass
    for level in range(1, 5):
        try:
            style = document.styles[f"Heading {level}"]
        except KeyError:
            continue
        if style.font.size is not None:
            theme["headings"][level]["size"] = round(style.font.size.pt, 2)
        if style.font.bold is not None:
            theme["headings"][level]["bold"] = bool(style.font.bold)
        if style.font.color is not None and style.font.color.rgb is not None:
            theme["headings"][level]["color"] = f"#{style.font.color.rgb}"
    return theme


# ---------------------------------------------------------------------------
# Block builder
# ---------------------------------------------------------------------------

class Builder:
    """Appends typed blocks to a python-docx document."""

    def __init__(self, document, theme: dict[str, Any] | None = None, warnings: list[str] | None = None,
                 base_dir: str | Path | None = None, document_dir: str | Path | None = None):
        self.document = document
        self.theme = theme or infer_theme(document)
        self.warnings: list[str] = warnings if warnings is not None else []
        self.base_dir = base_dir
        self.document_dir = document_dir
        self.counts = {"paragraphs": 0, "tables": 0, "images": 0, "formulas": 0, "sections": 0, "pageBreaks": 0}
        self.formula_number = self._count_existing_formulas()

    # -- helpers ---------------------------------------------------------
    def _count_existing_formulas(self) -> int:
        try:
            return len(self.document.element.body.findall(".//" + qn("m:oMath")))
        except Exception:
            return 0

    @property
    def section(self):
        return self.document.sections[-1]

    def available_width(self) -> Emu:
        return content_width(self.section)

    def add_paragraph(self, text=None, style: str | None = None, paragraph_format: dict | None = None,
                      run_format: dict | None = None):
        style_name = style or "Normal"
        try:
            paragraph = self.document.add_paragraph(style=style_name)
        except KeyError:
            self.warnings.append(f"style {style_name!r} does not exist; using Normal")
            paragraph = self.document.add_paragraph()
        if paragraph_format:
            apply_paragraph_format(paragraph, paragraph_format)
        add_rich_text(paragraph, text, run_format)
        self.counts["paragraphs"] += 1
        return paragraph

    def _body_format(self, block: dict, *, first_line: bool = True) -> dict[str, Any]:
        body = self.theme.get("body") or {}
        fmt: dict[str, Any] = {}
        if first_line and body.get("firstLineChars"):
            fmt["indent"] = {"firstLineChars": body["firstLineChars"]}
        block_format = block.get("format") or block.get("paragraphFormat")
        if isinstance(block_format, dict):
            fmt = merge(fmt, block_format)
        return fmt

    def _body_run_format(self, block: dict) -> dict[str, Any]:
        base: dict[str, Any] = {}
        for key in ("bold", "italic", "underline", "strike", "color", "size", "font", "highlight", "superscript", "subscript"):
            if block.get(key) is not None:
                base[key] = block[key]
        if block.get("runFormat"):
            base = merge(base, block["runFormat"])
        return base

    def build_blocks(self, blocks: list | None) -> None:
        if not blocks:
            return
        if not isinstance(blocks, list):
            raise EngineError("blocks must be a list", "BAD_BLOCKS")
        for block in blocks:
            self.build_block(block)

    def build_block(self, block: Any) -> None:
        if isinstance(block, str):
            self.add_paragraph(block, style="Normal", paragraph_format=self._body_format({}))
            return
        if not isinstance(block, dict):
            raise EngineError("each block must be an object or a string", "BAD_BLOCK")
        raw_type = block.get("type") or block.get("kind") or "paragraph"
        block_type = BLOCK_ALIASES.get(str(raw_type).lower())
        if block_type is None:
            raise EngineError(f"unknown block type {raw_type!r}", "BAD_BLOCK")
        method_name = "_block_" + re.sub(r"(?<!^)(?=[A-Z])", "_", block_type).lower()
        handler = getattr(self, method_name, None)
        if handler is None:
            raise EngineError(f"unsupported block type {raw_type!r}", "BAD_BLOCK")
        handler(block)

    # -- blocks ----------------------------------------------------------
    def _block_paragraph(self, block: dict) -> None:
        text = block.get("runs", block.get("text", ""))
        self.add_paragraph(
            text,
            style=block.get("style", "Normal"),
            paragraph_format=self._body_format(block),
            run_format=self._body_run_format(block),
        )

    def _block_heading(self, block: dict) -> None:
        try:
            level = int(block.get("level", 1))
        except (TypeError, ValueError):
            raise EngineError("heading level must be an integer", "BAD_HEADING")
        if level <= 0:
            style = "Title"
        else:
            style = f"Heading {min(level, 9)}"
        fmt = {}
        if block.get("format"):
            fmt = merge(fmt, block["format"])
        if "outline" not in fmt and level > 0:
            fmt["outline"] = min(level, 9)
        run_format = self._body_run_format(block)
        try:
            paragraph = self.document.add_paragraph(style=style)
        except KeyError:
            paragraph = self.document.add_paragraph(style="Normal")
            self.warnings.append(f"style {style!r} missing; created as Normal")
        apply_paragraph_format(paragraph, fmt)
        add_rich_text(paragraph, block.get("runs", block.get("text", "")), run_format)
        self.counts["paragraphs"] += 1

    def _block_title(self, block: dict) -> None:
        self._styled_single(block, style="Title", first_line=False)

    def _block_subtitle(self, block: dict) -> None:
        self._styled_single(block, style="Subtitle", first_line=False)

    def _block_caption(self, block: dict) -> None:
        self._styled_single(block, style=block.get("style", "Caption"), first_line=False)

    def _block_quote(self, block: dict) -> None:
        self._styled_single(block, style=block.get("style", "Quote"), first_line=False)

    def _styled_single(self, block: dict, *, style: str, first_line: bool) -> None:
        self.add_paragraph(
            block.get("runs", block.get("text", "")),
            style=style,
            paragraph_format=self._body_format(block, first_line=first_line),
            run_format=self._body_run_format(block),
        )

    def _new_ordered_numbering(self) -> int:
        """Create a fresh multilevel numbering definition so each ordered list restarts at 1."""
        numbering = self.document.part.numbering_part.element
        abstract_ids = [int(element.get(qn("w:abstractNumId"))) for element in numbering.findall(qn("w:abstractNum"))]
        num_ids = [int(element.get(qn("w:numId"))) for element in numbering.findall(qn("w:num"))]
        abstract_id = (max(abstract_ids) + 1) if abstract_ids else 0
        num_id = (max(num_ids) + 1) if num_ids else 1
        levels = []
        for ilvl in range(9):
            level_text = ".".join(f"%{index + 1}" for index in range(ilvl + 1)) + "."
            left = 420 * (ilvl + 1)
            levels.append(
                f'<w:lvl w:ilvl="{ilvl}"><w:start w:val="1"/><w:numFmt w:val="decimal"/>'
                f'<w:lvlText w:val="{level_text}"/><w:lvlJc w:val="left"/>'
                f'<w:pPr><w:ind w:left="{left}" w:hanging="360"/></w:pPr></w:lvl>'
            )
        abstract = parse_xml(
            f'<w:abstractNum {nsdecls("w")} w:abstractNumId="{abstract_id}">'
            f'<w:multiLevelType w:val="multilevel"/>{"".join(levels)}</w:abstractNum>'
        )
        first_num = numbering.find(qn("w:num"))
        if first_num is not None:
            first_num.addprevious(abstract)
        else:
            numbering.append(abstract)
        numbering.append(
            parse_xml(
                f'<w:num {nsdecls("w")} w:numId="{num_id}">'
                f'<w:abstractNumId w:val="{abstract_id}"/></w:num>'
            )
        )
        return num_id

    def _apply_numbering(self, paragraph, num_id: int, ilvl: int) -> None:
        pPr = paragraph._p.get_or_add_pPr()
        existing = pPr.find(qn("w:numPr"))
        if existing is not None:
            pPr.remove(existing)
        numPr = parse_xml(
            f'<w:numPr {nsdecls("w")}><w:ilvl w:val="{min(max(ilvl, 0), 8)}"/>'
            f'<w:numId w:val="{num_id}"/></w:numPr>'
        )
        insert_ordered(pPr, numPr, PPR_ORDER)

    def _block_list(self, block: dict) -> None:
        ordered = bool(block.get("ordered", block.get("numbered", False)))
        base = "List Number" if ordered else "List Bullet"
        items = block.get("items")
        if not isinstance(items, list):
            raise EngineError("list block requires an items array", "BAD_LIST")
        base_level = int(block.get("level", 1) or 1)
        ordered_numbering = self._new_ordered_numbering() if ordered else None
        item_index = 0
        for item in items:
            item_index += 1
            item_level = base_level
            run_format = self._body_run_format(block)
            text = item
            if isinstance(item, dict):
                item_level = int(item.get("level", base_level) or base_level)
                text = item.get("runs", item.get("text", ""))
                if item.get("bold") is not None:
                    run_format = merge(run_format, {"bold": item["bold"]})
            style = base if item_level <= 1 else f"{base} {min(item_level, 3)}"
            fmt = {"lineSpacing": (self.theme.get("body") or {}).get("lineSpacing", 1.5),
                   "spaceBefore": 0, "spaceAfter": 3}
            if isinstance(block.get("format"), dict):
                fmt = merge(fmt, block["format"])
            paragraph = self.add_paragraph(text, style=style, paragraph_format=fmt, run_format=run_format)
            if ordered and ordered_numbering is not None:
                self._apply_numbering(paragraph, ordered_numbering, item_level - 1)

    def _cell_spec(self, value: Any) -> dict[str, Any]:
        if isinstance(value, dict):
            return value
        if value is None:
            return {}
        return {"text": str(value)}

    def _block_table(self, block: dict) -> None:
        rows_spec = block.get("rows")
        if not isinstance(rows_spec, list) or not rows_spec:
            raise EngineError("table block requires a non-empty rows array", "BAD_TABLE")
        header_spec = block.get("header")
        header_row: list | None = None
        data_rows = rows_spec
        if isinstance(header_spec, list):
            header_row = header_spec
        elif header_spec is True:
            header_row = rows_spec[0]
            data_rows = rows_spec[1:]
        columns_spec = block.get("columns")
        expected = 0
        for row in rows_spec:
            if isinstance(row, list):
                expected = max(expected, len(row))
        if isinstance(columns_spec, list) and columns_spec and not isinstance(columns_spec[0], (dict, str)):
            if all(isinstance(entry, (int, float)) for entry in columns_spec):
                # A list of numbers could be widths; treat only when the count is small.
                expected = max(expected, len(columns_spec))
        ncols = len(columns_spec) if isinstance(columns_spec, list) and columns_spec else expected
        if isinstance(block.get("cols"), int):
            ncols = max(ncols, int(block["cols"]))
        if ncols <= 0:
            raise EngineError("cannot determine table column count", "BAD_TABLE")
        all_rows = ([header_row] if header_row is not None else []) + [row for row in data_rows if isinstance(row, list)]
        table = self.document.add_table(rows=len(all_rows), cols=ncols)
        try:
            table.style = block.get("style") or "Table Grid"
        except KeyError:
            self.warnings.append(f"table style {block.get('style')!r} not found; using Table Grid")
            table.style = "Table Grid"
        set_table_layout_fixed(table)
        set_table_alignment(table, block.get("align", "center"))
        table_cfg = self.theme.get("table") or {}
        border_spec = block.get("borders")
        if border_spec is None:
            border_spec = {
                "style": "single",
                "size": table_cfg.get("borderSize", 4),
                "color": table_cfg.get("borderColor", "#000000"),
            }
        set_table_borders(table, border_spec)
        padding = block.get("cellPadding") or table_cfg.get("padding")
        if padding:
            set_table_cell_margins(table, padding)
        widths = self._table_column_widths(block, columns_spec, ncols)
        total_width = sum(int(width) for width in widths)
        set_table_width(table, Emu(total_width))
        for column, width in zip(table.columns, widths):
            column.width = Emu(int(width))
        placements, occupied = self._plan_merges(all_rows, ncols)
        header_rows = 1 if header_row is not None else 0
        for row_index in range(len(all_rows)):
            if header_rows and row_index < header_rows:
                set_row_cant_split(table.rows[row_index])
                set_repeat_table_header(table.rows[row_index])
            if block.get("rowHeights") and row_index < len(block["rowHeights"]):
                set_row_height(table.rows[row_index], block["rowHeights"][row_index])
        for placement in placements:
            row_index, column_index, rowspan, colspan, cell_spec = placement
            is_header_cell = bool(header_rows and row_index < header_rows)
            cell = table.cell(row_index, column_index)
            if rowspan > 1 or colspan > 1:
                cell = cell.merge(table.cell(row_index + rowspan - 1, column_index + colspan - 1))
            self._write_table_cell(
                cell,
                cell_spec,
                is_header=is_header_cell,
                row_index=row_index,
                column_index=column_index,
                columns_total=ncols,
                table_cfg=table_cfg,
            )
            if block.get("zebra") and not is_header_cell and cell_spec.get("shading") is None:
                body_row = row_index - header_rows
                if body_row % 2 == 1 and table_cfg.get("zebraFill"):
                    set_cell_shading(cell, table_cfg["zebraFill"])
        self.counts["tables"] += 1
        caption = block.get("caption")
        if caption:
            position = str(block.get("captionPosition", "above")).lower()
            caption_paragraph = self.add_paragraph(
                caption,
                style="Caption",
                paragraph_format={"align": block.get("captionAlign", "center"), "spaceBefore": 6, "spaceAfter": 6},
                run_format=self._body_run_format(block),
            )
            if position in ("above", "top", "before"):
                table._tbl.addprevious(caption_paragraph._p)
                caption_paragraph.paragraph_format.keep_with_next = True

    def _plan_merges(self, all_rows: list, ncols: int) -> tuple[list, set]:
        placements = []
        occupied: set[tuple[int, int]] = set()
        row_count = len(all_rows)
        for row_index, row in enumerate(all_rows):
            column_index = 0
            for raw_cell in row:
                while (row_index, column_index) in occupied:
                    column_index += 1
                if column_index >= ncols:
                    break
                spec = self._cell_spec(raw_cell)
                colspan = max(1, int(spec.get("colspan", 1) or 1))
                rowspan = max(1, int(spec.get("rowspan", 1) or 1))
                colspan = min(colspan, ncols - column_index)
                rowspan = min(rowspan, row_count - row_index)
                placements.append((row_index, column_index, rowspan, colspan, spec))
                for r in range(row_index, row_index + rowspan):
                    for c in range(column_index, column_index + colspan):
                        occupied.add((r, c))
                column_index += colspan
            # Fill any untouched cells of this row so a merged region cannot leave holes.
            for column_index in range(ncols):
                if (row_index, column_index) not in occupied:
                    placements.append((row_index, column_index, 1, 1, {}))
                    occupied.add((row_index, column_index))
        return placements, occupied

    def _write_table_cell(self, cell, spec: dict, *, is_header: bool, row_index: int,
                          column_index: int, columns_total: int, table_cfg: dict) -> None:
        cell.text = ""
        paragraph = cell.paragraphs[0]
        align = spec.get("align")
        if align is None:
            align = "center" if is_header else "left"
        apply_paragraph_format(paragraph, {
            "align": align,
            "lineSpacing": table_cfg.get("lineSpacing", 1.0),
            "spaceBefore": 0,
            "spaceAfter": table_cfg.get("spaceAfter", 2),
        })
        run_format: dict[str, Any] = {
            "size": table_cfg.get("size", 10.5),
            "font": table_cfg.get("font"),
        }
        if is_header:
            run_format["bold"] = table_cfg.get("headerBold", True)
            run_format["color"] = table_cfg.get("headerColor", "#FFFFFF")
            run_format["font"] = table_cfg.get("headerFont") or run_format["font"]
            set_cell_shading(cell, table_cfg.get("headerFill"))
        for key in ("bold", "italic", "size", "color", "font", "underline"):
            if spec.get(key) is not None:
                run_format[key] = spec[key]
        runs = spec.get("runs")
        if runs is None:
            runs = spec.get("text", "")
        add_rich_text(paragraph, runs, run_format)
        if spec.get("verticalAlign"):
            cell.vertical_alignment = {
                "top": 0, "center": 1, "bottom": 3,
            }.get(str(spec["verticalAlign"]).lower(), 1)
        if spec.get("shading") is not None:
            set_cell_shading(cell, spec["shading"])
        if spec.get("borders") is not None:
            from common import set_cell_borders

            set_cell_borders(cell, spec["borders"])
        if spec.get("padding"):
            set_cell_margins(cell, spec["padding"])

    def _table_column_widths(self, block: dict, columns_spec: Any, ncols: int) -> list[int]:
        available = int(self.available_width())
        explicit: list[int | None] = [None] * ncols
        entries: list[Any] = []
        if isinstance(columns_spec, list) and columns_spec:
            entries = list(columns_spec[:ncols])
        elif isinstance(block.get("widths"), list):
            entries = list(block["widths"][:ncols])
        for index, entry in enumerate(entries):
            width = entry.get("width") if isinstance(entry, dict) else entry
            if width is None:
                continue
            if isinstance(width, str) and width.strip() == "":
                continue
            explicit[index] = int(parse_length(width, default_unit="cm"))
        missing = [index for index, width in enumerate(explicit) if width is None]
        if missing:
            specified = sum(width for width in explicit if width is not None)
            remaining = max(available - specified, int(available * 0.2))
            share = remaining // len(missing)
            for index in missing:
                explicit[index] = share
        total = sum(width for width in explicit if width is not None)
        if total <= 0:
            explicit = [available // ncols] * ncols
        elif total < int(available * 0.25):
            explicit = [available // ncols] * ncols
        return [int(width) for width in explicit]  # type: ignore[arg-type]

    def _block_image(self, block: dict) -> None:
        raw_path = block.get("path") or block.get("src")
        image_path = resolve_path(raw_path, self.base_dir)
        if not image_path.is_file() and self.document_dir is not None:
            alternative = resolve_path(raw_path, self.document_dir)
            if alternative.is_file():
                image_path = alternative
        width, height = image_dimensions(image_path, block.get("width"), block.get("height"))
        available = int(self.available_width())
        if int(width) > available:
            ratio = available / int(width)
            width = Emu(int(int(width) * ratio))
            height = Emu(int(int(height) * ratio))
        paragraph = self.document.add_paragraph()
        align = str(block.get("align", "center")).lower()
        apply_paragraph_format(paragraph, {
            "align": align,
            "spaceBefore": block.get("spaceBefore", 6),
            "spaceAfter": block.get("spaceAfter", 3),
            "lineSpacing": 1.0,
        })
        run = paragraph.add_run()
        run.add_picture(str(image_path), width=width, height=height)
        alt = block.get("alt") or block.get("caption") or image_path.name
        for doc_pr in paragraph._p.iter(qn("wp:docPr")):
            doc_pr.set("descr", str(alt))
            doc_pr.set("title", str(alt))
        self.counts["paragraphs"] += 1
        self.counts["images"] += 1
        caption = block.get("caption")
        if caption:
            paragraph.paragraph_format.keep_with_next = True
            caption_paragraph = self.add_paragraph(
                caption,
                style="Caption",
                paragraph_format={
                    "align": block.get("captionAlign", align),
                    "spaceBefore": 3, "spaceAfter": 10,
                },
            )
            caption_paragraph.paragraph_format.keep_with_next = False

    def _block_formula(self, block: dict) -> None:
        from formula import build_omml  # imported lazily so non-formula documents work without it

        try:
            omml = build_omml(block)
        except EngineError:
            raise
        except Exception as error:  # noqa: BLE001
            raise EngineError(f"cannot build formula: {error}", "FORMULA_ERROR")
        display = block.get("display", block.get("mode", "display") != "inline")
        paragraph = self.document.add_paragraph()
        align = str(block.get("align", "center")).lower()
        apply_paragraph_format(paragraph, merge({
            "align": "left" if display and block.get("number") else align,
            "spaceBefore": block.get("spaceBefore", 6),
            "spaceAfter": block.get("spaceAfter", 6),
            "lineSpacing": 1.2,
            "indent": {"left": 0, "right": 0, "firstLine": 0},
        }, block.get("format") or {}))
        number = block.get("number")
        if display and not number:
            from lxml import etree

            omml_para = etree.Element(f"{{{M_NS}}}oMathPara")
            math_pr = etree.SubElement(omml_para, f"{{{M_NS}}}oMathParaPr")
            jc = etree.SubElement(math_pr, f"{{{M_NS}}}jc")
            jc.set(f"{{{M_NS}}}val", {"center": "center", "left": "left", "right": "right"}.get(align, "center"))
            omml_para.append(omml)
            paragraph._p.append(omml_para)
        elif display and number:
            self._add_equation_number(paragraph, omml, number, block.get("numberFormat", "({n})"))
        else:
            paragraph._p.append(omml)
        self.counts["paragraphs"] += 1
        self.counts["formulas"] += 1
        caption = block.get("caption")
        if caption:
            self.add_paragraph(
                caption, style="Caption",
                paragraph_format={"align": block.get("captionAlign", "center"), "spaceBefore": 3, "spaceAfter": 8},
            )

    def _add_equation_number(self, paragraph, omml, number: Any, number_format: str = "({n})") -> None:
        from docx.enum.text import WD_TAB_ALIGNMENT, WD_TAB_LEADER

        width = int(self.available_width())
        tab_stops = paragraph.paragraph_format.tab_stops
        tab_stops.add_tab_stop(Emu(width // 2), WD_TAB_ALIGNMENT.CENTER, WD_TAB_LEADER.SPACES)
        tab_stops.add_tab_stop(Emu(width), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.SPACES)
        paragraph.add_run().add_tab()
        paragraph._p.append(omml)
        paragraph.add_run().add_tab()
        if number is True:
            self.formula_number += 1
            label = str(self.formula_number)
        else:
            label = str(number)
        text = number_format.replace("{n}", label) if "{n}" in number_format else f"({label})"
        run = paragraph.add_run(text)
        size = (self.theme.get("body") or {}).get("size", 12)
        if not isinstance(size, (int, float)):
            size = 12
        run.font.size = Pt(float(size))

    def _block_toc(self, block: dict) -> None:
        title = block.get("title", "目录")
        if title:
            paragraph = self.document.add_paragraph(style="TOC Heading")
            add_rich_text(paragraph, title, {"font": {"latin": "Arial", "eastAsia": "黑体"}, "size": 18, "bold": True, "color": "#1F3864"})
            self.counts["paragraphs"] += 1
        levels = block.get("levels", "1-3")
        if isinstance(levels, int):
            levels = f"1-{levels}"
        if isinstance(levels, (list, tuple)) and len(levels) == 2:
            levels = f"{levels[0]}-{levels[1]}"
        if not isinstance(levels, str):
            levels = "1-3"
        hyperlinks = "\\h " if block.get("hyperlinks", True) else ""
        instruction = f' TOC \\o "{levels}" {hyperlinks}\\z \\u '
        paragraph = self.document.add_paragraph()
        add_field(paragraph, instruction, "打开文档后按 F9 或右键“更新域”生成目录")
        self.counts["paragraphs"] += 1
        set_update_fields(self.document)
        if block.get("pageBreakAfter"):
            self._block_page_break({})

    def _block_page_break(self, block: dict) -> None:
        paragraph = self.document.add_paragraph()
        run = paragraph.add_run()
        run.add_break(WD_BREAK.PAGE)
        self.counts["paragraphs"] += 1
        self.counts["pageBreaks"] += 1

    def _block_spacer(self, block: dict) -> None:
        from docx.enum.text import WD_LINE_SPACING

        points = float(block.get("points", block.get("size", 12)))
        paragraph = self.document.add_paragraph()
        paragraph.paragraph_format.space_before = Pt(0)
        paragraph.paragraph_format.space_after = Pt(0)
        paragraph.paragraph_format.line_spacing = Pt(points)
        paragraph.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        self.counts["paragraphs"] += 1

    def _block_hr(self, block: dict) -> None:
        paragraph = self.document.add_paragraph()
        apply_paragraph_format(paragraph, {
            "spaceBefore": block.get("spaceBefore", 6),
            "spaceAfter": block.get("spaceAfter", 6),
            "lineSpacing": 1.0,
            "borders": {
                "bottom": {
                    "style": block.get("style", "single"),
                    "size": block.get("size", 6),
                    "color": block.get("color", "#BFBFBF"),
                    "space": 1,
                },
            },
        })
        self.counts["paragraphs"] += 1

    def _block_section(self, block: dict) -> None:
        previous = self.section
        new_section = self.document.add_section(WD_SECTION_START.NEW_PAGE)
        # Inherit the previous page geometry before overrides.
        new_section.page_width = previous.page_width
        new_section.page_height = previous.page_height
        new_section.orientation = previous.orientation
        new_section.top_margin = previous.top_margin
        new_section.bottom_margin = previous.bottom_margin
        new_section.left_margin = previous.left_margin
        new_section.right_margin = previous.right_margin
        new_section.header_distance = previous.header_distance
        new_section.footer_distance = previous.footer_distance
        if block.get("page"):
            apply_page_spec(self.document, new_section, block["page"])
        header = block.get("header")
        footer = block.get("footer")
        if header is None and footer is None:
            # Keep header/footer linked to the previous section.
            pass
        else:
            if header is not None:
                _write_header_footer(new_section.header, header, paragraph_style="Header")
            if footer is not None:
                _write_header_footer(new_section.footer, footer, paragraph_style="Footer")
        self.counts["sections"] += 1


# ---------------------------------------------------------------------------
# Public engine entry points
# ---------------------------------------------------------------------------

def create_document(request: dict) -> dict:
    base_dir = request.get("baseDir")
    path = resolve_path(request.get("path"), base_dir)
    overwrite = bool(request.get("overwrite", False))
    spec = request.get("spec") or {}
    if not isinstance(spec, dict):
        raise EngineError("spec must be an object", "BAD_SPEC")
    if path.exists() and not overwrite:
        raise EngineError(
            f"file already exists: {path}",
            "FILE_EXISTS",
            hint="pass overwrite=true to replace it, or choose another path",
        )
    if path.suffix.lower() != ".docx":
        raise EngineError("output path must end with .docx", "BAD_EXTENSION")
    path.parent.mkdir(parents=True, exist_ok=True)

    theme = resolve_theme(spec.get("theme"))
    document = Document()
    apply_theme_styles(document, theme, spec.get("styles"))
    page_spec = merge(theme.get("page") or {}, spec.get("page") or {})
    apply_page_spec(document, document.sections[0], page_spec)
    header_spec = spec.get("header", theme.get("header"))
    footer_spec = spec.get("footer", theme.get("footer"))
    apply_header_footer(document.sections[0], document, header_spec, footer_spec)
    set_document_properties(document, spec.get("properties"))

    builder = Builder(document, theme, base_dir=base_dir, document_dir=path.parent)
    builder.build_blocks(spec.get("blocks") or [])
    set_update_fields(document)
    document.save(str(path))
    # Reopen to guarantee the saved package is readable and to report real counts.
    saved = Document(str(path))
    from common import iter_body_blocks

    blocks = list(iter_body_blocks(saved))
    paragraphs = sum(1 for kind, _ in blocks if kind == "paragraph")
    tables = sum(1 for kind, _ in blocks if kind == "table")
    formulas = len(saved.element.body.findall(".//" + qn("m:oMath")))
    result = {
        "ok": True,
        "path": str(path),
        "bytes": path.stat().st_size,
        "theme": spec.get("theme", DEFAULT_THEME) if isinstance(spec.get("theme"), str) else spec.get("theme", {}).get("base", DEFAULT_THEME),
        "stats": {
            "paragraphs": paragraphs,
            "tables": tables,
            "images": builder.counts["images"],
            "formulas": formulas,
            "sections": len(saved.sections),
            "pageBreaks": builder.counts["pageBreaks"],
        },
        "warnings": builder.warnings,
        "created": datetime.datetime.now().isoformat(timespec="seconds"),
    }
    return result


# ---------------------------------------------------------------------------
# Reusable insertion for the edit engine
# ---------------------------------------------------------------------------

def insert_blocks(document, blocks: list, *, anchor=None, before: bool = False,
                  base_dir: str | Path | None = None, document_dir: str | Path | None = None,
                  theme: dict[str, Any] | None = None,
                  warnings: list[str] | None = None) -> dict:
    """Build blocks at the end of the body and move them next to ``anchor``.

    A ``section`` block cannot be inserted into an existing document; create it
    in the original specification instead.
    """
    if not isinstance(blocks, list) or not blocks:
        raise EngineError("insert_blocks requires a non-empty blocks array", "BAD_BLOCKS")
    for block in blocks:
        if isinstance(block, dict):
            block_type = BLOCK_ALIASES.get(str(block.get("type", "")).lower())
            if block_type == "section":
                raise EngineError("section blocks can only be used in create, not inserted", "BAD_BLOCK")
    body = document.element.body
    block_tags = (qn("w:p"), qn("w:tbl"))
    old_blocks = [child for child in body.iterchildren() if child.tag in block_tags]
    existing_count = len(old_blocks)
    builder = Builder(document, theme, warnings=warnings, base_dir=base_dir, document_dir=document_dir)
    builder.build_blocks(blocks)
    current_blocks = [child for child in body.iterchildren() if child.tag in block_tags]
    new_children = current_blocks[existing_count:]
    if anchor is not None and new_children:
        if before:
            for element in new_children:
                element.getparent().remove(element)
                anchor.addprevious(element)
        else:
            cursor = anchor
            for element in new_children:
                element.getparent().remove(element)
                cursor.addnext(element)
                cursor = element
    counts = dict(builder.counts)
    counts["warnings"] = builder.warnings
    return counts
