"""Read a Word ``.docx`` file back into structured data.

The phone-side plugin uses this module to "look at" an existing document
before editing it.  Four representations are available:

``json`` (default)
    A structural description: statistics, sections, used styles, heading
    outline, paragraphs (with explicit run formatting), tables (with merged
    cells resolved), pictures, formula count, headers and footers.  Paragraph
    and table indexes are stable so a later edit command can address them.

``markdown``
    A GitHub-flavoured Markdown rendering of the body.

``outline``
    Only the heading tree as Markdown, each heading tagged ``[p:index]``.

``text``
    Plain text in body order.

The module is intentionally read-only: it never writes the document.  It raises
:class:`common.EngineError` for files that are missing or are not Word
``.docx`` packages so the CLI can answer with structured JSON.
"""

from __future__ import annotations

import re
from pathlib import Path
from typing import Any

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph

from common import (
    EngineError,
    body_paragraph_elements,
    docx_app_properties,
    iter_body_blocks,
    paragraph_has_math,
    paragraph_page_break_before,
    resolve_path,
    set_bool,
)

__all__ = ["read_document"]

DEFAULT_MAX_CHARS = 40000
SUPPORTED_SUFFIXES = {".docx", ".docm", ".dotx", ".dotm"}
SUPPORTED_FORMATS = {"json", "markdown", "outline", "text"}
MAX_STYLE_ENTRIES = 80

#: XML tags resolved once; ``element.iter(tag)`` is called very often.
_TAG_W_P = qn("w:p")
_TAG_W_R = qn("w:r")
_TAG_W_RPR = qn("w:rPr")
_TAG_W_RSTYLE = qn("w:rStyle")
_TAG_W_T = qn("w:t")
_TAG_W_TAB = qn("w:tab")
_TAG_W_BR = qn("w:br")
_TAG_W_CR = qn("w:cr")
_TAG_W_DRAWING = qn("w:drawing")
_TAG_W_PICT = qn("w:pict")
_TAG_W_TBLHEADER = qn("w:tblHeader")
_TAG_W_SHD = qn("w:shd")
_TAG_W_VALIGN = qn("w:vAlign")
_TAG_W_OUTLINE = qn("w:outlineLvl")
_TAG_W_PPR = qn("w:pPr")
_TAG_W_PSTYLE = qn("w:pStyle")
_TAG_W_INSTR = qn("w:instrText")
_TAG_M_T = qn("m:t")
_TAG_M_OMATH = qn("m:oMath")
_TAG_WP_EXTENT = qn("wp:extent")
_TAG_A_BLIP = qn("a:blip")
_TAG_R_EMBED = qn("r:embed")
_TAG_R_LINK = qn("r:link")

_HEADING_RE = re.compile(r"^heading\s*([1-9])$", re.IGNORECASE)
_CJK_RE = re.compile(r"[\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff]")
_WORD_RE = re.compile(r"\b[\w']+\b")
_HEX_COLOR_RE = re.compile(r"^[0-9a-fA-F]{6}$")

_ALIGN_NAMES = {
    "LEFT": "left",
    "CENTER": "center",
    "RIGHT": "right",
    "JUSTIFY": "justify",
    "JUSTIFY_MED": "justify",
    "JUSTIFY_HI": "justify",
    "JUSTIFY_LOW": "justify",
    "THAI_JUSTIFY": "justify",
    "DISTRIBUTE": "distribute",
}

_SECTION_START_NAMES = {
    0: "continuous",
    1: "newColumn",
    2: "newPage",
    3: "evenPage",
    4: "oddPage",
}

_STYLE_TYPE_NAMES = {
    "PARAGRAPH": "paragraph",
    "CHARACTER": "character",
    "TABLE": "table",
}

_HEADER_ATTRS = (
    ("default", "header"),
    ("first", "first_page_header"),
    ("even", "even_page_header"),
)
_FOOTER_ATTRS = (
    ("default", "footer"),
    ("first", "first_page_footer"),
    ("even", "even_page_footer"),
)


# ---------------------------------------------------------------------------
# Small conversion helpers
# ---------------------------------------------------------------------------


def _int_or_none(value: Any) -> int | None:
    try:
        return int(value)
    except (TypeError, ValueError):
        return None


def _float_or_none(value: Any) -> float | None:
    try:
        return float(value)
    except (TypeError, ValueError):
        return None


def _on_off(element, default: bool = True) -> bool:
    """Read the ``w:val`` of an OOXML on/off element."""
    value = element.get(qn("w:val"))
    if value is None:
        return default
    return value.strip().lower() not in ("false", "0", "off", "none")


def _length_cm(length: Any) -> float | None:
    if length is None:
        return None
    try:
        return round(float(length.cm), 2)
    except AttributeError:
        return round(float(length) / 360000.0, 2)


def _length_pt(length: Any) -> float | None:
    if length is None:
        return None
    try:
        return round(float(length.pt), 2)
    except AttributeError:
        return round(float(length) / 12700.0, 2)


def _alignment_name(value: Any) -> str | None:
    if value is None:
        return None
    name = getattr(value, "name", None)
    if name is None:
        return str(value).strip().lower() or None
    return _ALIGN_NAMES.get(name, name.lower())


def _iso_datetime(value: Any) -> str | None:
    if value is None:
        return None
    isoformat = getattr(value, "isoformat", None)
    if callable(isoformat):
        try:
            return isoformat()
        except (TypeError, ValueError):
            pass
    return str(value)


def _basename(value: Any) -> str | None:
    if not value:
        return None
    text = str(value).replace("\\", "/").rstrip("/")
    if not text:
        return None
    return text.rsplit("/", 1)[-1] or None


# ---------------------------------------------------------------------------
# Text extraction
# ---------------------------------------------------------------------------


def _visible_text(element) -> str:
    """Collect the text a reader actually sees in a paragraph-like element.

    Includes run text, field *results* (``w:t`` inside the field), OMML math
    text (``m:t``), tabs and line/page breaks.  Field instructions and deleted
    revisions are deliberately skipped.
    """
    parts: list[str] = []
    for node in element.iter():
        tag = node.tag
        if tag == _TAG_W_T or tag == _TAG_M_T:
            parts.append(node.text or "")
        elif tag == _TAG_W_TAB:
            parts.append("\t")
        elif tag == _TAG_W_BR or tag == _TAG_W_CR:
            parts.append("\n")
    return "".join(parts)


def _markdown_text(element) -> str:
    """Paragraph text where inline OMML math becomes ``$...$``."""
    parts: list[str] = []
    for node in element.iter():
        tag = node.tag
        if tag == _TAG_M_OMATH:
            math_text = "".join(t.text or "" for t in node.iter(_TAG_M_T))
            if math_text.strip():
                parts.append("$" + math_text + "$")
        elif tag == _TAG_W_T:
            parts.append(node.text or "")
        elif tag == _TAG_W_TAB:
            parts.append("\t")
        elif tag == _TAG_W_BR or tag == _TAG_W_CR:
            parts.append("\n")
    return "".join(parts)


def _count_words(text: str) -> int:
    """Chinese characters count one each; Latin words match ``\\b[\\w']+\\b``."""
    if not text:
        return 0
    chinese = len(_CJK_RE.findall(text))
    latin_text = _CJK_RE.sub(" ", text)
    return chinese + len(_WORD_RE.findall(latin_text))


# ---------------------------------------------------------------------------
# Styles / outline information
# ---------------------------------------------------------------------------


def _fallback_style_name(element) -> str:
    pPr = element.find(_TAG_W_PPR)
    if pPr is not None:
        pStyle = pPr.find(_TAG_W_PSTYLE)
        if pStyle is not None:
            return pStyle.get(qn("w:val")) or ""
    return ""


def _paragraph_style_object(element, document):
    try:
        return Paragraph(element, document).style
    except Exception:  # noqa: BLE001 - style lookup must never break reading
        return None


def _paragraph_style_name(element, document) -> str:
    style = _paragraph_style_object(element, document)
    if style is not None:
        try:
            return style.name
        except Exception:  # noqa: BLE001
            pass
    return _fallback_style_name(element)


def _style_outline_level(style) -> int | None:
    """Zero-based outline level declared by a style or inherited from its base.

    OOXML allows ``w:outlineLvl`` values 0-9, where 9 marks body text ("no
    outline level").  Only 0-8 address a real heading level and are returned.
    """
    current = style
    seen: set[int] = set()
    while current is not None:
        element = getattr(current, "element", None)
        key = id(element) if element is not None else id(current)
        if key in seen:
            return None
        seen.add(key)
        try:
            name = (current.name or "").strip()
        except Exception:  # noqa: BLE001
            name = ""
        match = _HEADING_RE.match(name)
        if match:
            return int(match.group(1)) - 1
        if element is not None:
            pPr = element.find(_TAG_W_PPR)
            if pPr is not None:
                outline = pPr.find(_TAG_W_OUTLINE)
                if outline is not None:
                    value = _int_or_none(outline.get(qn("w:val")))
                    if value is not None:
                        return value if 0 <= value <= 8 else None
        try:
            current = current.base_style
        except Exception:  # noqa: BLE001
            current = None
    return None


def _paragraph_outline_level(element, style) -> int | None:
    """Zero-based outline level for a body paragraph, or ``None``.

    An explicit ``w:outlineLvl`` wins over the paragraph style; the value 9
    means "body text" in OOXML and therefore yields ``None``.
    """
    pPr = element.find(_TAG_W_PPR)
    if pPr is not None:
        outline = pPr.find(_TAG_W_OUTLINE)
        if outline is not None:
            value = _int_or_none(outline.get(qn("w:val")))
            if value is not None:
                return value if 0 <= value <= 8 else None
    if style is not None:
        return _style_outline_level(style)
    return None


def _is_title_style(style_name: str) -> bool:
    return (style_name or "").strip().lower() == "title"


def _is_list_style(style_name: str) -> bool:
    lowered = (style_name or "").strip().lower()
    return lowered.startswith("list bullet") or lowered.startswith("list number")


# ---------------------------------------------------------------------------
# Headers / footers
# ---------------------------------------------------------------------------


def _has_page_fields(element) -> bool:
    for instruction in element.iter(_TAG_W_INSTR):
        text = (instruction.text or "").upper()
        if "PAGE" in text:  # PAGE and NUMPAGES
            return True
    return False


def _collect_header_footer(document, attrs):
    """Return ``(entries, paragraph_elements)`` for one header/footer family."""
    entries: list[dict[str, Any]] = []
    elements: list[Any] = []
    for section_index, section in enumerate(document.sections):
        for type_name, attribute in attrs:
            header_footer = getattr(section, attribute)
            try:
                linked = bool(header_footer.is_linked_to_previous)
            except Exception:  # noqa: BLE001
                linked = True
            if linked:
                entries.append(
                    {"section": section_index, "type": type_name, "linked": True}
                )
                continue
            paragraphs: list[dict[str, Any]] = []
            has_page_fields = False
            try:
                paragraph_list = list(header_footer.paragraphs)
            except Exception:  # noqa: BLE001
                paragraph_list = []
            for paragraph in paragraph_list:
                element = paragraph._p
                text = _visible_text(element)
                if _has_page_fields(element):
                    has_page_fields = True
                elements.append(element)
                if not text.strip():
                    continue
                paragraphs.append(
                    {"text": text, "style": _paragraph_style_name(element, document)}
                )
            entry: dict[str, Any] = {
                "section": section_index,
                "type": type_name,
                "paragraphs": paragraphs,
            }
            if has_page_fields:
                entry["hasPageFields"] = True
            entries.append(entry)
    return entries, elements


def _header_footer_comments(document) -> list[str]:
    comments: list[str] = []
    for kind, attrs in (("header", _HEADER_ATTRS), ("footer", _FOOTER_ATTRS)):
        try:
            entries, _ = _collect_header_footer(document, attrs)
        except Exception:  # noqa: BLE001 - comments are optional decoration
            continue
        for entry in entries:
            if entry.get("linked"):
                continue
            text = " / ".join(
                paragraph["text"] for paragraph in entry.get("paragraphs") or []
            )
            text = text.replace("\n", " ").strip()
            if not text:
                continue
            # Make sure the comment payload cannot terminate the comment.
            safe = text.replace("--", "\u2014").replace(">", "\u00bb")
            comments.append(
                f"<!-- {kind} (section {entry['section']}): {safe} -->"
            )
    return comments


# ---------------------------------------------------------------------------
# Run formatting
# ---------------------------------------------------------------------------


def _run_infos(paragraph_element) -> list[dict[str, Any]]:
    runs: list[dict[str, Any]] = []
    for run_element in paragraph_element.iter(_TAG_W_R):
        text = _visible_text(run_element)
        if text == "":
            continue
        item: dict[str, Any] = {"text": text}
        rPr = run_element.find(_TAG_W_RPR)
        if rPr is not None:
            bold = rPr.find(qn("w:b"))
            if bold is not None:
                item["bold"] = _on_off(bold)
            italic = rPr.find(qn("w:i"))
            if italic is not None:
                item["italic"] = _on_off(italic)
            underline = rPr.find(qn("w:u"))
            if underline is not None:
                value = (underline.get(qn("w:val")) or "single").strip().lower()
                item["underline"] = value not in ("none", "false", "0")
            strike = rPr.find(qn("w:strike"))
            if strike is not None:
                item["strike"] = _on_off(strike)
            color = rPr.find(qn("w:color"))
            if color is not None:
                value = (color.get(qn("w:val")) or "").strip()
                if _HEX_COLOR_RE.match(value):
                    item["color"] = "#" + value.upper()
            size = rPr.find(qn("w:sz"))
            if size is not None:
                half_points = _float_or_none(size.get(qn("w:val")))
                if half_points is not None:
                    item["sizePt"] = round(half_points / 2.0, 1)
            fonts = rPr.find(qn("w:rFonts"))
            if fonts is not None:
                latin = (
                    fonts.get(qn("w:ascii"))
                    or fonts.get(qn("w:hAnsi"))
                    or fonts.get(qn("w:cs"))
                )
                if latin:
                    item["font"] = latin
                east_asia = fonts.get(qn("w:eastAsia"))
                if east_asia:
                    item["fontEastAsia"] = east_asia
            vertical = rPr.find(qn("w:vertAlign"))
            if vertical is not None:
                value = (vertical.get(qn("w:val")) or "").strip().lower()
                if value == "superscript":
                    item["superscript"] = True
                elif value == "subscript":
                    item["subscript"] = True
        runs.append(item)
    return runs


# ---------------------------------------------------------------------------
# Paragraphs, outline, images
# ---------------------------------------------------------------------------


def _image_filename(drawing, document) -> str | None:
    blip = drawing.find(".//" + _TAG_A_BLIP)
    if blip is None:
        return None
    relationship_id = blip.get(_TAG_R_EMBED) or blip.get(_TAG_R_LINK)
    if not relationship_id:
        return None
    try:
        relationship = document.part.rels[relationship_id]
    except Exception:  # noqa: BLE001 - broken relationship should not break reading
        return None
    try:
        part = relationship.target_part
        name = _basename(getattr(part, "partname", None))
        if name:
            return name
    except Exception:  # noqa: BLE001
        pass
    return _basename(getattr(relationship, "target_ref", None))


def _image_info(drawing, paragraph_index: int, image_index: int, document) -> dict[str, Any]:
    info: dict[str, Any] = {
        "index": image_index,
        "paragraph": paragraph_index,
        "widthCm": None,
        "heightCm": None,
    }
    extent = drawing.find(".//" + _TAG_WP_EXTENT)
    if extent is not None:
        width = _float_or_none(extent.get("cx"))
        height = _float_or_none(extent.get("cy"))
        if width is not None:
            info["widthCm"] = round(width / 360000.0, 2)
        if height is not None:
            info["heightCm"] = round(height / 360000.0, 2)
    filename = _image_filename(drawing, document)
    if filename:
        info["filename"] = filename
    return info


# ---------------------------------------------------------------------------
# Tables
# ---------------------------------------------------------------------------


def _row_cells(row, table) -> list:
    try:
        return list(row.cells)
    except Exception:  # noqa: BLE001 - fall back to raw <w:tc> elements
        try:
            from docx.table import _Cell as CellProxy

            return [CellProxy(tc, table) for tc in row._tr.tc_lst]
        except Exception:  # noqa: BLE001
            return []


def _cell_text(cell) -> str:
    texts = [_visible_text(paragraph) for paragraph in cell._tc.findall(_TAG_W_P)]
    return "\n".join(texts).strip()


def _cell_grid_span(cell) -> int:
    try:
        return max(1, int(cell.grid_span))
    except Exception:  # noqa: BLE001
        return 1


def _cell_alignment(cell, document) -> str | None:
    for paragraph_element in cell._tc.findall(_TAG_W_P):
        try:
            paragraph = Paragraph(paragraph_element, document)
            alignment = paragraph.paragraph_format.alignment
        except Exception:  # noqa: BLE001
            continue
        if alignment is not None:
            return _alignment_name(alignment)
    return None


def _cell_is_bold(cell) -> bool:
    for run_element in cell._tc.iter(_TAG_W_R):
        rPr = run_element.find(_TAG_W_RPR)
        if rPr is None:
            continue
        bold = rPr.find(qn("w:b"))
        if bold is not None and _on_off(bold):
            return True
    return False


def _cell_decoration(cell, document) -> dict[str, Any]:
    result: dict[str, Any] = {}
    tcPr = cell._tc.tcPr
    if tcPr is None:
        return result
    shading = tcPr.find(_TAG_W_SHD)
    if shading is not None:
        fill = (shading.get(qn("w:fill")) or "").strip()
        if _HEX_COLOR_RE.match(fill):
            result["shading"] = "#" + fill.upper()
    vertical = tcPr.find(_TAG_W_VALIGN)
    if vertical is not None:
        value = (vertical.get(qn("w:val")) or "").strip().lower()
        if value in ("top", "center", "bottom", "both"):
            result["verticalAlign"] = value
    alignment = _cell_alignment(cell, document)
    if alignment:
        result["align"] = alignment
    if _cell_is_bold(cell):
        result["bold"] = True
    return result


def _is_header_row(row) -> bool:
    trPr = row._tr.trPr
    if trPr is None:
        return False
    header = trPr.find(_TAG_W_TBLHEADER)
    if header is None:
        return False
    return _on_off(header)


def _table_json(table, index: int, document) -> dict[str, Any]:
    """Describe a table, collapsing horizontally / vertically merged cells."""
    try:
        rows = list(table.rows)
    except Exception:  # noqa: BLE001
        rows = []
    grid = [_row_cells(row, table) for row in rows]

    columns = 0
    try:
        columns = len(table.columns)
    except Exception:  # noqa: BLE001
        columns = max((len(cells) for cells in grid), default=0)

    data: dict[str, Any] = {"index": index, "rows": len(rows), "columns": columns}
    try:
        style = table.style
        if style is not None and style.name and style.name != "Normal Table":
            data["style"] = style.name
    except Exception:  # noqa: BLE001
        pass
    if rows:
        try:
            if _is_header_row(rows[0]):
                data["headerRow"] = True
        except Exception:  # noqa: BLE001
            pass

    seen: set[int] = set()
    cells: list[list[dict[str, Any]]] = []
    for row_index, row_cells in enumerate(grid):
        output_row: list[dict[str, Any]] = []
        for cell in row_cells:
            key = id(cell._tc)
            if key in seen:
                continue  # continuation of a horizontal (or vertical) merge
            seen.add(key)
            item: dict[str, Any] = {"text": _cell_text(cell)}
            span = _cell_grid_span(cell)
            if span > 1:
                item["colspan"] = span
            rowspan = 1
            for later in range(row_index + 1, len(grid)):
                if any(other._tc is cell._tc for other in grid[later]):
                    rowspan += 1
                else:
                    break
            if rowspan > 1:
                item["rowspan"] = rowspan
            item.update(_cell_decoration(cell, document))
            output_row.append(item)
        if output_row:
            cells.append(output_row)
    data["cells"] = cells
    return data


def _table_grid_rows(table_data: dict[str, Any], markdown: bool) -> list[list[str]]:
    """Expand merged cells to a rectangular grid of display strings."""
    rows = table_data.get("cells") or []
    columns = _int_or_none(table_data.get("columns")) or 0
    if columns <= 0:
        columns = max((len(row) for row in rows), default=0)
    if columns <= 0:
        return []

    occupancy: dict[int, int] = {}
    grid_rows: list[list[str]] = []
    for row in rows:
        pending = list(row)
        output: list[str] = []
        column = 0
        active = dict(occupancy)
        while column < columns:
            if active.get(column, 0) > 0:
                output.append(" ")
                column += 1
                continue
            if not pending:
                output.append(" ")
                column += 1
                continue
            cell = pending.pop(0)
            span = max(1, _int_or_none(cell.get("colspan")) or 1)
            while len(output) < column + span:
                output.append(" ")
            text = str(cell.get("text") or "")
            if markdown:
                text = text.replace("|", "\\|").replace("\r", " ").replace("\n", "<br>")
            else:
                text = text.replace("\r", " ").replace("\n", " ").replace("\t", " ")
            output[column] = text
            rowspan = _int_or_none(cell.get("rowspan")) or 1
            if rowspan > 1:
                for offset in range(span):
                    occupancy[column + offset] = rowspan - 1
            column += span
        for key, value in active.items():
            remaining = value - 1
            if remaining > 0:
                occupancy[key] = remaining
            else:
                occupancy.pop(key, None)
        grid_rows.append(output[:columns])
    return grid_rows


def _markdown_table(table_data: dict[str, Any]) -> str:
    rows = _table_grid_rows(table_data, markdown=True)
    if not rows or not rows[0]:
        return ""
    header = rows[0]
    lines = [
        "| " + " | ".join(header) + " |",
        "| " + " | ".join("---" for _ in header) + " |",
    ]
    for row in rows[1:]:
        lines.append("| " + " | ".join(row) + " |")
    return "\n".join(lines)


def _text_table(table_data: dict[str, Any]) -> str:
    rows = _table_grid_rows(table_data, markdown=False)
    return "\n".join(" | ".join(row) for row in rows)


# ---------------------------------------------------------------------------
# Sections, properties, styles
# ---------------------------------------------------------------------------


def _sections_json(document) -> list[dict[str, Any]]:
    sections: list[dict[str, Any]] = []
    for index, section in enumerate(document.sections):
        try:
            orientation = (
                "landscape"
                if section.orientation == WD_ORIENT.LANDSCAPE
                else "portrait"
            )
        except Exception:  # noqa: BLE001
            orientation = "portrait"
        start_type = "newPage"
        try:
            value = _int_or_none(getattr(section.start_type, "value", None))
            if value is not None:
                start_type = _SECTION_START_NAMES.get(value, start_type)
        except Exception:  # noqa: BLE001
            pass
        columns: dict[str, Any] = {"count": 1, "spaceCm": 0.0}
        columns_element = section._sectPr.find(qn("w:cols"))
        if columns_element is not None:
            count = _int_or_none(columns_element.get(qn("w:num")))
            if count is not None and count > 0:
                columns["count"] = count
            space = _int_or_none(columns_element.get(qn("w:space")))
            if space is not None:
                columns["spaceCm"] = round(space / 1440.0 * 2.54, 2)
        sections.append(
            {
                "index": index,
                "pageWidthCm": _length_cm(section.page_width),
                "pageHeightCm": _length_cm(section.page_height),
                "orientation": orientation,
                "marginsCm": {
                    "top": _length_cm(section.top_margin),
                    "right": _length_cm(section.right_margin),
                    "bottom": _length_cm(section.bottom_margin),
                    "left": _length_cm(section.left_margin),
                    "header": _length_cm(section.header_distance),
                    "footer": _length_cm(section.footer_distance),
                    "gutter": _length_cm(section.gutter),
                },
                "columns": columns,
                "startType": start_type,
            }
        )
    return sections


def _properties_json(document) -> dict[str, Any]:
    core = document.core_properties

    def text(attribute: str) -> str:
        value = getattr(core, attribute, None)
        return "" if value is None else str(value)

    return {
        "title": text("title"),
        "subject": text("subject"),
        "author": text("author"),
        "keywords": text("keywords"),
        "comments": text("comments"),
        "category": text("category"),
        "lastModifiedBy": text("last_modified_by"),
        "created": _iso_datetime(getattr(core, "created", None)),
        "modified": _iso_datetime(getattr(core, "modified", None)),
    }


def _style_type_name(style) -> str:
    try:
        style_type = style.type
    except Exception:  # noqa: BLE001
        return "paragraph"
    if style_type == WD_STYLE_TYPE.PARAGRAPH:
        return "paragraph"
    if style_type == WD_STYLE_TYPE.CHARACTER:
        return "character"
    if style_type == WD_STYLE_TYPE.TABLE:
        return "table"
    name = getattr(style_type, "name", None)
    return _STYLE_TYPE_NAMES.get(str(name).upper(), "paragraph")


def _style_east_asia(style) -> str | None:
    element = getattr(style, "element", None)
    if element is None:
        return None
    rPr = getattr(element, "rPr", None)
    if rPr is None:
        return None
    fonts = rPr.find(qn("w:rFonts"))
    if fonts is None:
        return None
    return fonts.get(qn("w:eastAsia"))


def _style_font_json(style) -> dict[str, Any]:
    result: dict[str, Any] = {}
    try:
        font = style.font
    except Exception:  # noqa: BLE001
        return result
    try:
        latin = font.name
        if latin:
            result["latin"] = latin
    except Exception:  # noqa: BLE001
        pass
    east_asia = _style_east_asia(style)
    if east_asia:
        result["eastAsia"] = east_asia
    try:
        size = font.size
        if size is not None:
            result["sizePt"] = round(float(size.pt), 2)
    except Exception:  # noqa: BLE001
        pass
    for attribute, key in (("bold", "bold"), ("italic", "italic")):
        try:
            value = getattr(font, attribute)
        except Exception:  # noqa: BLE001
            continue
        if value is not None:
            result[key] = bool(value)
    try:
        rgb = font.color.rgb
        if rgb is not None:
            result["color"] = "#" + str(rgb).upper()
    except Exception:  # noqa: BLE001
        pass
    return result


def _style_paragraph_json(style) -> dict[str, Any]:
    result: dict[str, Any] = {}
    try:
        paragraph_format = style.paragraph_format
    except Exception:  # noqa: BLE001 - character styles have no paragraph format
        return result
    try:
        alignment = _alignment_name(paragraph_format.alignment)
        if alignment:
            result["align"] = alignment
    except Exception:  # noqa: BLE001
        pass
    try:
        line_spacing = paragraph_format.line_spacing
        if isinstance(line_spacing, float):
            result["lineSpacing"] = round(line_spacing, 2)
        elif line_spacing is not None:
            value = _length_pt(line_spacing)
            if value is not None:
                result["lineSpacing"] = value
    except Exception:  # noqa: BLE001
        pass
    try:
        space_before = _length_pt(paragraph_format.space_before)
        if space_before is not None:
            result["spaceBeforePt"] = space_before
        space_after = _length_pt(paragraph_format.space_after)
        if space_after is not None:
            result["spaceAfterPt"] = space_after
        first_line = _length_cm(paragraph_format.first_line_indent)
        if first_line is not None:
            result["firstLineIndentCm"] = first_line
        left_indent = _length_cm(paragraph_format.left_indent)
        if left_indent is not None:
            result["leftIndentCm"] = left_indent
    except Exception:  # noqa: BLE001
        pass
    outline = _style_outline_level(style)
    if outline is not None:
        result["outlineLevel"] = outline + 1
    return result


def _style_json(style) -> dict[str, Any]:
    type_name = _style_type_name(style)
    data: dict[str, Any] = {"type": type_name}
    try:
        base = style.base_style
        if base is not None:
            data["basedOn"] = base.name
    except Exception:  # noqa: BLE001
        pass
    if type_name == "paragraph":
        try:
            following = style.next_paragraph_style
            if following is not None:
                following_name = following.name
                # python-docx reports the style itself when ``w:next`` is
                # absent; only an explicitly different next style is useful.
                if following_name and following_name != style.name:
                    data["next"] = following_name
        except Exception:  # noqa: BLE001 - missing ``w:next`` is fine
            pass
    data["font"] = _style_font_json(style)
    data["paragraph"] = _style_paragraph_json(style)
    return data


def _styles_json(document, blocks, header_footer_paragraphs) -> dict[str, Any]:
    """Describe the styles actually used in the document (max 80)."""
    used: list[Any] = []
    seen: set[int] = set()

    def remember(style) -> None:
        if style is None:
            return
        element = getattr(style, "element", None)
        key = id(element) if element is not None else id(style)
        if key in seen:
            return
        seen.add(key)
        used.append(style)

    by_style_id: dict[str, Any] = {}
    try:
        for style in document.styles:
            try:
                by_style_id[style.style_id] = style
            except Exception:  # noqa: BLE001
                continue
    except Exception:  # noqa: BLE001
        pass

    def scan_paragraph(element) -> None:
        remember(_paragraph_style_object(element, document))
        for run_element in element.iter(_TAG_W_R):
            rPr = run_element.find(_TAG_W_RPR)
            if rPr is None:
                continue
            rStyle = rPr.find(_TAG_W_RSTYLE)
            if rStyle is None:
                continue
            style_id = rStyle.get(qn("w:val"))
            if style_id:
                remember(by_style_id.get(style_id))

    for kind, element in blocks:
        if kind == "paragraph":
            scan_paragraph(element)
            continue
        try:
            table = Table(element, document)
            remember(table.style)
        except Exception:  # noqa: BLE001
            pass
        for paragraph_element in element.iter(_TAG_W_P):
            scan_paragraph(paragraph_element)

    for element in header_footer_paragraphs:
        scan_paragraph(element)

    result: dict[str, Any] = {}
    for style in used[:MAX_STYLE_ENTRIES]:
        try:
            name = style.name
        except Exception:  # noqa: BLE001
            continue
        if not name or name in result:
            continue
        result[name] = _style_json(style)
    return result


# ---------------------------------------------------------------------------
# Statistics
# ---------------------------------------------------------------------------


def _stats_json(document, paragraph_elements, table_elements, path: Path) -> dict[str, Any]:
    text = _visible_text(document.element.body)
    stats: dict[str, Any] = {
        "paragraphs": len(paragraph_elements),
        "tables": len(table_elements),
        "words": _count_words(text),
        "characters": len(text),
    }
    app_properties = docx_app_properties(path)
    pages = app_properties.get("pages")
    if isinstance(pages, int):
        stats["pageCount"] = pages
    return stats


# ---------------------------------------------------------------------------
# JSON representation
# ---------------------------------------------------------------------------


def _json_payload(document, path: Path, include: dict[str, bool]) -> dict[str, Any]:
    blocks = list(iter_body_blocks(document))
    paragraph_elements = [element for kind, element in blocks if kind == "paragraph"]
    table_elements = [element for kind, element in blocks if kind == "table"]

    paragraph_infos: list[dict[str, Any]] = []
    outline: list[dict[str, Any]] = []
    images: list[dict[str, Any]] = []
    for index, element in enumerate(paragraph_elements):
        style = _paragraph_style_object(element, document)
        style_name = style.name if style is not None else _fallback_style_name(element)
        raw_level = _paragraph_outline_level(element, style)
        text = _visible_text(element)
        info: dict[str, Any] = {"index": index, "style": style_name, "text": text}
        if raw_level is not None:
            info["outlineLevel"] = raw_level + 1
        if paragraph_has_math(element):
            info["hasMath"] = True
        drawings = list(element.iter(_TAG_W_DRAWING))
        if drawings or element.find(".//" + _TAG_W_PICT) is not None:
            info["hasImage"] = True
        if paragraph_page_break_before(element):
            info["pageBreakBefore"] = True
        if include["runs"]:
            info["runs"] = _run_infos(element)
        paragraph_infos.append(info)
        # ``outline`` is the navigation tree: heading levels 1-8 only.  Level 9
        # (a raw outlineLvl of 9, i.e. body text) never reaches this branch.
        if raw_level is not None and 1 <= raw_level + 1 <= 8 and text.strip():
            outline.append(
                {"level": raw_level + 1, "text": text, "paragraph": index}
            )
        for drawing in drawings:
            images.append(_image_info(drawing, index, len(images), document))

    tables = [
        _table_json(Table(element, document), index, document)
        for index, element in enumerate(table_elements)
    ]

    headers: list[dict[str, Any]] | None = None
    footers: list[dict[str, Any]] | None = None
    header_footer_paragraphs: list[Any] = []
    if include["headersFooters"] or include["styles"]:
        headers, header_paragraphs = _collect_header_footer(document, _HEADER_ATTRS)
        footers, footer_paragraphs = _collect_header_footer(document, _FOOTER_ATTRS)
        header_footer_paragraphs = header_paragraphs + footer_paragraphs

    try:
        byte_size = path.stat().st_size
    except OSError:
        byte_size = 0

    payload: dict[str, Any] = {
        "ok": True,
        "path": str(path),
        "bytes": byte_size,
        "stats": _stats_json(document, paragraph_elements, table_elements, path),
    }
    if include["properties"]:
        payload["properties"] = _properties_json(document)
    payload["sections"] = _sections_json(document)
    if include["styles"]:
        payload["styles"] = _styles_json(
            document, blocks, header_footer_paragraphs
        )
    payload["outline"] = outline
    payload["paragraphs"] = paragraph_infos
    payload["tables"] = tables
    payload["images"] = images
    payload["formulaCount"] = len(list(document.element.body.iter(_TAG_M_OMATH)))
    if include["headersFooters"]:
        payload["headers"] = headers or []
        payload["footers"] = footers or []
    payload["truncated"] = False
    return payload


# ---------------------------------------------------------------------------
# Markdown / outline / plain text representations
# ---------------------------------------------------------------------------


def _markdown_heading_level(element, style, style_name: str) -> int | None:
    raw_level = _paragraph_outline_level(element, style)
    if raw_level is not None:
        return raw_level + 1
    if _is_title_style(style_name):
        return 1
    return None


def _markdown_block(element, document) -> str:
    style = _paragraph_style_object(element, document)
    style_name = style.name if style is not None else _fallback_style_name(element)
    text = _markdown_text(element).strip()
    level = _markdown_heading_level(element, style, style_name)
    if level is not None:
        if not text:
            return ""
        return "#" * max(1, min(level, 9)) + " " + text
    if _is_list_style(style_name):
        if not text:
            return ""
        return "- " + text
    return text


def _build_markdown(document, include: dict[str, bool]) -> str:
    blocks: list[str] = []
    for kind, element in iter_body_blocks(document):
        if kind == "paragraph":
            block = _markdown_block(element, document)
            if block:
                blocks.append(block)
            for drawing in element.iter(_TAG_W_DRAWING):
                filename = _image_filename(drawing, document) or "image"
                blocks.append(f"![image]({filename})")
            continue
        try:
            table_data = _table_json(Table(element, document), 0, document)
            block = _markdown_table(table_data)
        except Exception:  # noqa: BLE001 - one broken table must not break reading
            block = ""
        if block:
            blocks.append(block)
    if include["headersFooters"]:
        comments = _header_footer_comments(document)
        if comments:
            blocks.append("\n".join(comments))
    return "\n\n".join(blocks).strip()


def _build_outline(document) -> str:
    lines: list[str] = []
    for index, element in enumerate(body_paragraph_elements(document)):
        style = _paragraph_style_object(element, document)
        style_name = style.name if style is not None else _fallback_style_name(element)
        level = _markdown_heading_level(element, style, style_name)
        if level is None:
            continue
        text = _visible_text(element).strip().replace("\n", " ")
        if not text:
            continue
        lines.append(
            "#" * max(1, min(level, 9)) + " " + text + f" [p:{index}]"
        )
    return "\n".join(lines)


def _build_text(document) -> str:
    blocks: list[str] = []
    for kind, element in iter_body_blocks(document):
        if kind == "paragraph":
            text = _visible_text(element).replace("\n", " ").replace("\r", " ").strip()
            if text:
                blocks.append(text)
            continue
        try:
            table_data = _table_json(Table(element, document), 0, document)
            block = _text_table(table_data)
        except Exception:  # noqa: BLE001
            block = ""
        if block.strip():
            blocks.append(block)
    return "\n\n".join(blocks).strip()


# ---------------------------------------------------------------------------
# Request handling
# ---------------------------------------------------------------------------


def _resolve_source(request: dict[str, Any]) -> Path:
    path = resolve_path(request.get("path"), request.get("baseDir"))
    if path.is_dir() or not path.is_file():
        raise EngineError(
            f"file not found: {path}",
            "FILE_NOT_FOUND",
            hint="Pass a path relative to baseDir, or an absolute path to an existing .docx file.",
        )
    if path.suffix.lower() not in SUPPORTED_SUFFIXES:
        raise EngineError(
            f"not a Word .docx document: {path.name}",
            "NOT_DOCX",
            hint="Only .docx (Word 2007 and newer) files can be read.",
        )
    return path


def _open_document(path: Path):
    try:
        return Document(str(path))
    except Exception as error:  # noqa: BLE001 - every failure is "not a docx"
        raise EngineError(
            f"cannot open {path.name} as a Word .docx document: {error}",
            "NOT_DOCX",
            hint="Re-save the file as .docx (Word 2007 or newer) and retry.",
        ) from error


def _requested_format(request: dict[str, Any]) -> str:
    value = request.get("format")
    if value is None:
        return "json"
    fmt = str(value).strip().lower()
    if fmt == "md":
        fmt = "markdown"
    if fmt not in SUPPORTED_FORMATS:
        raise EngineError(
            f"unknown read format {value!r}; use one of: "
            + ", ".join(sorted(SUPPORTED_FORMATS)),
            "BAD_FORMAT",
        )
    return fmt


def _requested_include(request: dict[str, Any]) -> dict[str, bool]:
    include = {
        "runs": True,
        "styles": False,
        "headersFooters": True,
        "properties": True,
    }
    raw = request.get("include")
    if isinstance(raw, dict):
        for key in include:
            if key in raw and raw[key] is not None:
                include[key] = set_bool(raw[key])
    return include


def _requested_max_chars(request: dict[str, Any]) -> int:
    value = request.get("maxChars")
    if value is None:
        return DEFAULT_MAX_CHARS
    try:
        number = int(value)
    except (TypeError, ValueError):
        raise EngineError("maxChars must be an integer", "BAD_REQUEST")
    if number < 1:
        raise EngineError("maxChars must be at least 1", "BAD_REQUEST")
    return number


def _truncate(content: str, max_chars: int) -> tuple[str, bool]:
    if max_chars and len(content) > max_chars:
        return content[:max_chars], True
    return content, False


# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------


def read_document(request: dict) -> dict:
    """Read ``request['path']`` and return a JSON-serialisable result object."""
    if not isinstance(request, dict):
        raise EngineError("read request must be a JSON object", "BAD_REQUEST")
    path = _resolve_source(request)
    fmt = _requested_format(request)
    include = _requested_include(request)
    document = _open_document(path)

    if fmt == "json":
        return _json_payload(document, path, include)

    max_chars = _requested_max_chars(request)
    if fmt == "markdown":
        content, truncated = _truncate(_build_markdown(document, include), max_chars)
    elif fmt == "outline":
        content, truncated = _truncate(_build_outline(document), max_chars)
    else:
        content, truncated = _truncate(_build_text(document), max_chars)
    return {
        "ok": True,
        "format": fmt,
        "path": str(path),
        "content": content,
        "truncated": truncated,
    }
