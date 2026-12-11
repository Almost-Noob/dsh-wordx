"""Shared helpers for the Word Forge engine.

The engine is a set of pure-Python modules driving ``python-docx`` (plus
``lxml`` for OOXML math).  Everything in this module is intentionally free of
CLI concerns so the create / read / edit / formula / render modules can be
tested independently.
"""

from __future__ import annotations

import json
import re
import zipfile
from pathlib import Path
from typing import Any, Iterable, Sequence

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_ALIGN_VERTICAL, WD_ROW_HEIGHT_RULE, WD_TABLE_ALIGNMENT
from docx.enum.text import (
    WD_ALIGN_PARAGRAPH,
    WD_COLOR_INDEX,
    WD_LINE_SPACING,
    WD_TAB_ALIGNMENT,
    WD_TAB_LEADER,
    WD_UNDERLINE,
)
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Emu, Inches, Mm, Pt, RGBColor, Twips

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

#: One inch in EMU (English Metric Unit).
EMU_PER_INCH = 914400
#: One point in EMU.
EMU_PER_PT = 12700
#: Pixels are interpreted at the conventional 96 dpi when converting to EMU.
EMU_PER_PX = 9525

#: Chinese font-size names mapped to points, the way Word's UI names them.
CHINESE_FONT_SIZES: dict[str, float] = {
    "初号": 42,
    "小初": 36,
    "一号": 26,
    "小一": 24,
    "二号": 22,
    "小二": 18,
    "三号": 16,
    "小三": 15,
    "四号": 14,
    "小四": 12,
    "五号": 10.5,
    "小五": 9,
    "六号": 7.5,
    "小六": 6.5,
    "七号": 5.5,
    "八号": 5,
}

#: Named colors accepted next to ``#rrggbb`` values.
NAMED_COLORS: dict[str, str] = {
    "black": "000000",
    "white": "FFFFFF",
    "red": "FF0000",
    "green": "008000",
    "blue": "0000FF",
    "yellow": "FFFF00",
    "orange": "FFA500",
    "purple": "800080",
    "gray": "808080",
    "grey": "808080",
    "lightgray": "D3D3D3",
    "lightgrey": "D3D3D3",
    "darkgray": "A9A9A9",
    "darkgrey": "A9A9A9",
}

ALIGN: dict[str, Any] = {
    "left": WD_ALIGN_PARAGRAPH.LEFT,
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
    "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
    "distribute": WD_ALIGN_PARAGRAPH.DISTRIBUTE,
    "both": WD_ALIGN_PARAGRAPH.JUSTIFY,
}

UNDERLINE: dict[str, Any] = {
    "single": WD_UNDERLINE.SINGLE,
    "double": WD_UNDERLINE.DOUBLE,
    "thick": WD_UNDERLINE.THICK,
    "dotted": WD_UNDERLINE.DOTTED,
    "dash": WD_UNDERLINE.DASH,
    "dotdash": WD_UNDERLINE.DOT_DASH,
    "dashdot": WD_UNDERLINE.DOT_DASH,
    "wave": WD_UNDERLINE.WAVY,
    "wavy": WD_UNDERLINE.WAVY,
    "none": WD_UNDERLINE.NONE,
}

HIGHLIGHT: dict[str, Any] = {
    "yellow": WD_COLOR_INDEX.YELLOW,
    "green": WD_COLOR_INDEX.BRIGHT_GREEN,
    "cyan": WD_COLOR_INDEX.TURQUOISE,
    "turquoise": WD_COLOR_INDEX.TURQUOISE,
    "magenta": WD_COLOR_INDEX.PINK,
    "pink": WD_COLOR_INDEX.PINK,
    "blue": WD_COLOR_INDEX.BLUE,
    "red": WD_COLOR_INDEX.RED,
    "darkblue": WD_COLOR_INDEX.DARK_BLUE,
    "darkred": WD_COLOR_INDEX.DARK_RED,
    "darkgreen": WD_COLOR_INDEX.GREEN,
    "gray": WD_COLOR_INDEX.GRAY_25,
    "grey": WD_COLOR_INDEX.GRAY_25,
    "lightgray": WD_COLOR_INDEX.GRAY_25,
    "black": WD_COLOR_INDEX.BLACK,
    "none": WD_COLOR_INDEX.AUTO,
}

TAB_ALIGN: dict[str, Any] = {
    "left": WD_TAB_ALIGNMENT.LEFT,
    "center": WD_TAB_ALIGNMENT.CENTER,
    "right": WD_TAB_ALIGNMENT.RIGHT,
    "decimal": WD_TAB_ALIGNMENT.DECIMAL,
    "bar": WD_TAB_ALIGNMENT.BAR,
}

TAB_LEADER: dict[str, Any] = {
    "none": WD_TAB_LEADER.SPACES,
    "dot": WD_TAB_LEADER.DOTS,
    "dots": WD_TAB_LEADER.DOTS,
    "hyphen": WD_TAB_LEADER.DASHES,
    "underscore": WD_TAB_LEADER.LINES,
    "line": WD_TAB_LEADER.LINES,
    "heavy": WD_TAB_LEADER.HEAVY,
    "middleDot": WD_TAB_LEADER.MIDDLE_DOT,
}

VERTICAL_ALIGN: dict[str, Any] = {
    "top": WD_ALIGN_VERTICAL.TOP,
    "center": WD_ALIGN_VERTICAL.CENTER,
    "bottom": WD_ALIGN_VERTICAL.BOTTOM,
    "both": WD_ALIGN_VERTICAL.BOTH,
}

#: OOXML child order for ``w:pPr`` so inserted elements stay schema-valid.
PPR_ORDER = [
    "w:pStyle", "w:keepNext", "w:keepLines", "w:pageBreakBefore", "w:framePr",
    "w:widowControl", "w:numPr", "w:suppressLineNumbers", "w:pBdr", "w:shd",
    "w:tabs", "w:suppressAutoHyphens", "w:kinsoku", "w:wordWrap",
    "w:overflowPunct", "w:topLinePunct", "w:autoSpaceDE", "w:autoSpaceDN",
    "w:bidi", "w:adjustRightInd", "w:snapToGrid", "w:spacing", "w:ind",
    "w:contextualSpacing", "w:mirrorIndents", "w:suppressOverlap", "w:jc",
    "w:textDirection", "w:textAlignment", "w:textboxTightWrap",
    "w:outlineLvl", "w:divId", "w:cnfStyle", "w:rPr", "w:sectPr", "w:pPrChange",
]

TRPR_ORDER = [
    "w:cnfStyle", "w:divId", "w:gridBefore", "w:gridAfter", "w:wBefore",
    "w:wAfter", "w:cantSplit", "w:trHeight", "w:tblHeader",
    "w:tblCellSpacing", "w:jc", "w:hidden", "w:ins", "w:del", "w:trPrChange",
]

TCPR_ORDER = [
    "w:cnfStyle", "w:tcW", "w:gridSpan", "w:hMerge", "w:vMerge",
    "w:tcBorders", "w:shd", "w:noWrap", "w:tcMar", "w:textDirection",
    "w:tcFitText", "w:vAlign", "w:hideMark", "w:headers", "w:cellIns",
    "w:cellDel", "w:cellMerge", "w:tcPrChange",
]

TBLPR_ORDER = [
    "w:tblStyle", "w:tblpPr", "w:tblOverlap", "w:bidiVisual",
    "w:tblStyleRowBandSize", "w:tblStyleColBandSize", "w:tblW", "w:jc",
    "w:tblCellSpacing", "w:tblInd", "w:tblBorders", "w:shd", "w:tblLayout",
    "w:tblCellMar", "w:tblLook", "w:tblCaption", "w:tblDescription",
]

SECTPR_ORDER = [
    "w:footnotePr", "w:endnotePr", "w:type", "w:pgSz", "w:pgMar",
    "w:paperSrc", "w:pgBorders", "w:lnNumType", "w:pgNumType", "w:cols",
    "w:formProt", "w:vAlign", "w:noEndnote", "w:titlePg", "w:textDirection",
    "w:bidi", "w:rtlGutter", "w:docGrid", "w:printerSettings", "w:sectPrChange",
]

RPR_ORDER = [
    "w:rStyle", "w:rFonts", "w:b", "w:bCs", "w:i", "w:iCs", "w:caps",
    "w:smallCaps", "w:strike", "w:dstrike", "w:outline", "w:shadow",
    "w:emboss", "w:imprint", "w:noProof", "w:snapToGrid", "w:vanish",
    "w:webHidden", "w:color", "w:spacing", "w:w", "w:kern", "w:position",
    "w:sz", "w:szCs", "w:highlight", "w:u", "w:effect", "w:bdr", "w:shd",
    "w:fitText", "w:vertAlign", "w:rtl", "w:cs", "w:em", "w:lang",
    "w:eastAsianLayout", "w:specVanish", "w:oMath",
]


class EngineError(Exception):
    """A failure the phone-side CLI reports as structured JSON."""

    def __init__(self, message: str, code: str = "ENGINE_ERROR", hint: str | None = None):
        super().__init__(message)
        self.message = message
        self.code = code
        self.hint = hint

    def to_dict(self) -> dict[str, Any]:
        payload: dict[str, Any] = {"code": self.code, "message": self.message}
        if self.hint:
            payload["hint"] = self.hint
        return payload


# ---------------------------------------------------------------------------
# Units, colors, enums
# ---------------------------------------------------------------------------

_LENGTH_RE = re.compile(r"^\s*(-?\d+(?:\.\d+)?)\s*(cm|mm|m|in|inch|pt|px|emu)?\s*$", re.IGNORECASE)


def parse_length(value: Any, default_unit: str = "cm", *, allow_none: bool = True) -> Emu | None:
    """Parse ``"2.54cm"`` / ``"12pt"`` / ``"1in"`` / ``120px`` / ``24`` into EMU.

    A bare number uses ``default_unit``.  ``None`` is returned for ``None``
    when ``allow_none`` is set.
    """
    if value is None:
        if allow_none:
            return None
        raise EngineError("expected a length but received null", "BAD_LENGTH")
    if isinstance(value, Emu):
        return value
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return _unit_to_emu(float(value), default_unit)
    if isinstance(value, str):
        text = value.strip()
        match = _LENGTH_RE.match(text)
        if not match:
            raise EngineError(
                f"cannot parse length {value!r}; use a number plus cm/mm/in/pt/px/emu",
                "BAD_LENGTH",
            )
        number = float(match.group(1))
        unit = (match.group(2) or default_unit).lower()
        return _unit_to_emu(number, unit)
    raise EngineError(f"cannot parse length {value!r}", "BAD_LENGTH")


def _unit_to_emu(number: float, unit: str) -> Emu:
    unit = unit.lower()
    if unit == "cm":
        return Emu(int(round(number * 360000)))
    if unit == "mm":
        return Emu(int(round(number * 36000)))
    if unit in ("in", "inch"):
        return Emu(int(round(number * EMU_PER_INCH)))
    if unit == "pt":
        return Emu(int(round(number * EMU_PER_PT)))
    if unit == "px":
        return Emu(int(round(number * EMU_PER_PX)))
    if unit == "emu":
        return Emu(int(round(number)))
    if unit == "m":
        return Emu(int(round(number * 36000000)))
    raise EngineError(f"unknown length unit {unit!r}", "BAD_LENGTH")


def parse_font_size(value: Any, *, allow_none: bool = True) -> Pt | None:
    """Parse a font size: points number, length string, or Chinese size name."""
    if value is None:
        if allow_none:
            return None
        raise EngineError("expected a font size but received null", "BAD_SIZE")
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return Pt(float(value))
    if isinstance(value, str):
        text = value.strip()
        if text in CHINESE_FONT_SIZES:
            return Pt(CHINESE_FONT_SIZES[text])
        length = parse_length(text, default_unit="pt")
        if length is None:
            raise EngineError(f"cannot parse font size {value!r}", "BAD_SIZE")
        return Pt(int(round(length.emu / EMU_PER_PT * 2)) / 2)
    raise EngineError(f"cannot parse font size {value!r}", "BAD_SIZE")


def parse_color(value: Any) -> RGBColor | None:
    """Parse ``"#1F4E79"`` / ``"1F4E79"`` / a common color name; ``"auto"`` is None."""
    if value is None:
        return None
    if isinstance(value, RGBColor):
        return value
    if not isinstance(value, str):
        raise EngineError(f"cannot parse color {value!r}", "BAD_COLOR")
    text = value.strip().lower()
    if text in ("", "auto", "none", "inherit"):
        return None
    if text in NAMED_COLORS:
        text = NAMED_COLORS[text].lower()
    text = text.lstrip("#")
    if re.fullmatch(r"[0-9a-f]{6}", text):
        return RGBColor(int(text[0:2], 16), int(text[2:4], 16), int(text[4:6], 16))
    if re.fullmatch(r"[0-9a-f]{3}", text):
        return RGBColor(int(text[0] * 2, 16), int(text[1] * 2, 16), int(text[2] * 2, 16))
    raise EngineError(f"cannot parse color {value!r}; use #RRGGBB", "BAD_COLOR")


def color_hex(value: Any) -> str:
    """Return a bare 6-digit hex color for XML attributes (``auto`` stays ``auto``)."""
    if value is None or (isinstance(value, str) and value.strip().lower() in ("auto", "none", "inherit", "")):
        return "auto"
    color = parse_color(value)
    if color is None:
        return "auto"
    return str(color)


def alignment(value: Any) -> Any | None:
    if value is None:
        return None
    key = str(value).strip().lower()
    if key not in ALIGN:
        raise EngineError(f"unknown alignment {value!r}", "BAD_ALIGN")
    return ALIGN[key]


def set_bool(value: Any) -> bool:
    if isinstance(value, str):
        return value.strip().lower() not in ("false", "0", "no", "off", "")
    return bool(value)


# ---------------------------------------------------------------------------
# Ordered XML insertion
# ---------------------------------------------------------------------------

def _local(tag: str) -> str:
    return tag if ":" not in tag else tag


def insert_ordered(parent, child, order: Sequence[str]) -> None:
    """Insert ``child`` into ``parent`` at its schema-defined position."""
    child_tag = child.tag
    child_key = child_tag
    if child_tag.startswith("{"):
        from lxml import etree

        child_key = etree.QName(child_tag).localname
        child_key = "w:" + child_key
    try:
        wanted = order.index(child_key)
    except ValueError:
        parent.append(child)
        return
    for existing in list(parent):
        tag = existing.tag
        if not isinstance(tag, str):
            continue
        if tag.startswith("{"):
            existing_key = "w:" + tag.rsplit("}", 1)[1]
        else:
            existing_key = tag
        if existing_key in order and order.index(existing_key) > wanted:
            existing.addprevious(child)
            return
    parent.append(child)


def get_or_add_ordered(parent, tag: str, order: Sequence[str]):
    """Return the first child with ``tag``, or add one in schema order."""
    found = parent.find(qn(tag))
    if found is not None:
        return found
    child = parse_xml(f'<{tag} {nsdecls("w", "m", "r")}/>')
    insert_ordered(parent, child, order)
    return child


def remove_child(parent, tag: str) -> None:
    child = parent.find(qn(tag))
    if child is not None:
        parent.remove(child)


# ---------------------------------------------------------------------------
# Paragraph and run formatting
# ---------------------------------------------------------------------------

def apply_paragraph_format(paragraph, spec: dict[str, Any] | None) -> None:
    """Apply a Word Forge paragraph format object to a python-docx paragraph."""
    if not spec:
        return
    fmt = paragraph.paragraph_format
    pPr = paragraph._p.get_or_add_pPr()

    align_value = spec.get("align", spec.get("alignment"))
    if align_value is not None:
        fmt.alignment = alignment(align_value)

    if "spaceBefore" in spec:
        fmt.space_before = parse_length(spec["spaceBefore"], default_unit="pt")
    if "spaceAfter" in spec:
        fmt.space_after = parse_length(spec["spaceAfter"], default_unit="pt")

    if "lineSpacing" in spec:
        raw = spec["lineSpacing"]
        rule = str(spec.get("lineRule", "auto")).lower()
        if isinstance(raw, (int, float)) and not isinstance(raw, bool) and rule in ("auto", "multiple", "multiline"):
            fmt.line_spacing = float(raw)
        elif isinstance(raw, str) and _LENGTH_RE.match(raw) and rule in ("auto", "multiple", "multiline"):
            # "1.5" parses as a length with default_unit pt, so treat unit-less values as a multiple.
            number = _LENGTH_RE.match(raw).group(1) if _LENGTH_RE.match(raw) else raw
            unit = _LENGTH_RE.match(raw).group(2) if _LENGTH_RE.match(raw) else None
            if unit is None:
                fmt.line_spacing = float(number)
            else:
                fmt.line_spacing = parse_length(raw, default_unit="pt")
                fmt.line_spacing_rule = (
                    WD_LINE_SPACING.EXACTLY if rule in ("exact", "exactly") else WD_LINE_SPACING.AT_LEAST
                )
        else:
            fmt.line_spacing = parse_length(raw, default_unit="pt")
            if rule in ("exact", "exactly"):
                fmt.line_spacing_rule = WD_LINE_SPACING.EXACTLY
            elif rule in ("atLeast", "at_least", "minimum"):
                fmt.line_spacing_rule = WD_LINE_SPACING.AT_LEAST

    indent = spec.get("indent")
    if isinstance(indent, dict):
        if "left" in indent:
            fmt.left_indent = parse_length(indent["left"], default_unit="cm")
        if "right" in indent:
            fmt.right_indent = parse_length(indent["right"], default_unit="cm")
        if "firstLine" in indent:
            fmt.first_line_indent = parse_length(indent["firstLine"], default_unit="cm")
        if "hanging" in indent:
            fmt.first_line_indent = parse_length(indent["hanging"], default_unit="cm") * -1
        ind = pPr.find(qn("w:ind"))
        if ind is None and any(ch in indent for ch in ("firstLineChars", "leftChars", "rightChars")):
            ind = get_or_add_ordered(pPr, "w:ind", PPR_ORDER)
        if ind is not None:
            if "firstLineChars" in indent:
                ind.set(qn("w:firstLineChars"), str(int(round(float(indent["firstLineChars"]) * 100))))
                ind.attrib.pop(qn("w:firstLine"), None)
            if "leftChars" in indent:
                ind.set(qn("w:leftChars"), str(int(round(float(indent["leftChars"]) * 100))))
            if "rightChars" in indent:
                ind.set(qn("w:rightChars"), str(int(round(float(indent["rightChars"]) * 100))))

    for key, attr in (
        ("keepNext", "keep_with_next"),
        ("keepLines", "keep_together"),
        ("pageBreakBefore", "page_break_before"),
        ("widowControl", "widow_control"),
    ):
        if key in spec:
            setattr(fmt, attr, set_bool(spec[key]))

    if "outline" in spec and spec["outline"] is not None:
        level = int(spec["outline"])
        if level <= 0:
            remove_child(pPr, "w:outlineLvl")
        else:
            pPr.get_or_add_outlineLvl().val = min(level - 1, 8)

    tabs = spec.get("tabs")
    if isinstance(tabs, list):
        fmt.tab_stops.clear_all()
        for tab in tabs:
            if not isinstance(tab, dict):
                continue
            position = parse_length(tab.get("position"), default_unit="cm")
            tab_align = TAB_ALIGN.get(str(tab.get("align", "left")).lower())
            leader = TAB_LEADER.get(str(tab.get("leader", "none")).lower())
            if position is not None and tab_align is not None and leader is not None:
                fmt.tab_stops.add_tab_stop(position, tab_align, leader)

    shading = spec.get("shading")
    if shading is not None:
        fill = color_hex(shading)
        shd = get_or_add_ordered(pPr, "w:shd", PPR_ORDER)
        shd.set(qn("w:val"), "clear")
        shd.set(qn("w:color"), "auto")
        shd.set(qn("w:fill"), fill)

    borders = spec.get("borders")
    if borders is not None:
        apply_paragraph_borders(pPr, borders)

    if "contextualSpacing" in spec:
        el = get_or_add_ordered(pPr, "w:contextualSpacing", PPR_ORDER)
        el.set(qn("w:val"), "true" if set_bool(spec["contextualSpacing"]) else "false")
    if "snapToGrid" in spec:
        el = get_or_add_ordered(pPr, "w:snapToGrid", PPR_ORDER)
        el.set(qn("w:val"), "true" if set_bool(spec["snapToGrid"]) else "false")


def _border_xml(side: str, spec: Any) -> str:
    if spec is True:
        spec = {}
    if not isinstance(spec, dict):
        raise EngineError(f"border {side} must be an object", "BAD_BORDER")
    style = str(spec.get("style", "single"))
    size = int(spec.get("size", 8))
    color = color_hex(spec.get("color"))
    space = int(spec.get("space", 1))
    return (
        f'<w:{side} {nsdecls("w")} w:val="{style}" w:sz="{size}" '
        f'w:space="{space}" w:color="{color}"/>'
    )


def apply_paragraph_borders(pPr, spec: Any) -> None:
    if spec in (None, False, "none"):
        remove_child(pPr, "w:pBdr")
        return
    if spec is True:
        spec = {"bottom": {}}
    if not isinstance(spec, dict):
        raise EngineError("paragraph borders must be an object", "BAD_BORDER")
    pBdr = get_or_add_ordered(pPr, "w:pBdr", PPR_ORDER)
    for side in ("top", "left", "bottom", "right", "between"):
        if side in spec:
            existing = pBdr.find(qn(f"w:{side}"))
            if existing is not None:
                pBdr.remove(existing)
            if spec[side] is None or spec[side] == "none":
                continue
            pBdr.append(parse_xml(_border_xml(side, spec[side])))


def apply_run_format(run, spec: dict[str, Any] | None) -> None:
    """Apply a Word Forge run format object to a python-docx run."""
    if not spec:
        return
    font = run.font

    if "bold" in spec:
        font.bold = set_bool(spec["bold"])
    if "italic" in spec:
        font.italic = set_bool(spec["italic"])
    if "underline" in spec:
        value = spec["underline"]
        if isinstance(value, str) and value.lower() in UNDERLINE:
            font.underline = UNDERLINE[value.lower()]
        else:
            font.underline = set_bool(value)
    if "strike" in spec:
        font.strike = set_bool(spec["strike"])
    if "doubleStrike" in spec:
        font.double_strike = set_bool(spec["doubleStrike"])
    if "superscript" in spec and set_bool(spec["superscript"]):
        font.superscript = True
    if "subscript" in spec and set_bool(spec["subscript"]):
        font.subscript = True
    if "vertAlign" in spec:
        value = str(spec["vertAlign"]).lower()
        font.superscript = value == "superscript"
        font.subscript = value == "subscript"
    if "smallCaps" in spec:
        font.small_caps = set_bool(spec["smallCaps"])
    if "allCaps" in spec:
        font.all_caps = set_bool(spec["allCaps"])
    if "color" in spec:
        color = parse_color(spec["color"])
        if color is not None:
            font.color.rgb = color
    if "size" in spec:
        size = parse_font_size(spec["size"])
        if size is not None:
            font.size = size
    if "highlight" in spec:
        key = str(spec["highlight"]).strip().lower()
        if key in HIGHLIGHT:
            font.highlight_color = HIGHLIGHT[key]
    if "font" in spec:
        apply_font_family(run, spec["font"])
    if any(k in spec for k in ("fontLatin", "fontEastAsia", "fontAscii", "fontHAnsi")):
        apply_font_family(run, {
            "latin": spec.get("fontLatin"),
            "eastAsia": spec.get("fontEastAsia"),
            "ascii": spec.get("fontAscii"),
            "hAnsi": spec.get("fontHAnsi"),
        })
    if "charSpacing" in spec:
        spacing = parse_length(spec["charSpacing"], default_unit="pt")
        rPr = run._element.get_or_add_rPr()
        el = get_or_add_ordered(rPr, "w:spacing", RPR_ORDER)
        el.set(qn("w:val"), str(int(round(spacing.emu / EMU_PER_PT * 20))))
    if "shading" in spec:
        rPr = run._element.get_or_add_rPr()
        shd = get_or_add_ordered(rPr, "w:shd", RPR_ORDER)
        shd.set(qn("w:val"), "clear")
        shd.set(qn("w:color"), "auto")
        shd.set(qn("w:fill"), color_hex(spec["shading"]))


def apply_font_family(run, spec: Any) -> None:
    """Set ``w:rFonts`` ascii / hAnsi / eastAsia / cs on a run."""
    if spec is None:
        return
    if isinstance(spec, str):
        spec = {"latin": spec, "eastAsia": spec, "hAnsi": spec}
    if not isinstance(spec, dict):
        raise EngineError("font must be a name or an object", "BAD_FONT")
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = get_or_add_ordered(rPr, "w:rFonts", RPR_ORDER)
    latin = spec.get("latin") or spec.get("ascii")
    if latin:
        rFonts.set(qn("w:ascii"), str(latin))
        rFonts.set(qn("w:hAnsi"), str(spec.get("hAnsi") or latin))
    if spec.get("eastAsia"):
        rFonts.set(qn("w:eastAsia"), str(spec["eastAsia"]))
    if spec.get("cs"):
        rFonts.set(qn("w:cs"), str(spec["cs"]))


# ---------------------------------------------------------------------------
# Inline rich text
# ---------------------------------------------------------------------------

_INLINE_TOKEN = re.compile(
    r"(\*\*\*.+?\*\*\*|\*\*.+?\*\*|\*[^*]+?\*|~~.+?~~|`[^`]+?`|\[[^\]]+\]\([^)]+\))",
    re.DOTALL,
)


def parse_inline(text: str) -> list[dict[str, Any]]:
    """Parse the lightweight inline markup used by ``text`` fields.

    Supported: ``**bold**``, ``*italic*``, ``***bold italic***``,
    ``~~strike~~``, ```code``` and ``[label](https://url)``.  Unmatched
    markers stay literal.
    """
    runs: list[dict[str, Any]] = []
    position = 0
    for match in _INLINE_TOKEN.finditer(text):
        if match.start() > position:
            runs.append({"text": text[position:match.start()]})
        token = match.group(0)
        if token.startswith("***") and token.endswith("***"):
            runs.append({"text": token[3:-3], "bold": True, "italic": True})
        elif token.startswith("**") and token.endswith("**"):
            runs.append({"text": token[2:-2], "bold": True})
        elif token.startswith("*") and token.endswith("*") and len(token) > 2:
            runs.append({"text": token[1:-1], "italic": True})
        elif token.startswith("~~") and token.endswith("~~"):
            runs.append({"text": token[2:-2], "strike": True})
        elif token.startswith("`") and token.endswith("`"):
            runs.append({"text": token[1:-1], "font": "Consolas", "size": 10.5})
        elif token.startswith("["):
            label, url = token[1:-1].split("](", 1)
            runs.append({"text": label, "link": url})
        else:
            runs.append({"text": token})
        position = match.end()
    if position < len(text):
        runs.append({"text": text[position:]})
    return runs


def add_rich_text(paragraph, spec: Any, base_format: dict[str, Any] | None = None) -> None:
    """Append text or explicit run objects to a paragraph."""
    if spec is None:
        return
    base = dict(base_format or {})
    if isinstance(spec, str):
        runs_spec = parse_inline(spec)
    elif isinstance(spec, list):
        runs_spec = spec
    elif isinstance(spec, dict):
        runs_spec = [spec]
    else:
        raise EngineError(f"cannot render text from {type(spec).__name__}", "BAD_TEXT")

    for item in runs_spec:
        if isinstance(item, str):
            item = {"text": item}
        if not isinstance(item, dict):
            raise EngineError("runs must be strings or objects", "BAD_TEXT")
        text = str(item.get("text", ""))
        fmt = {**base, **{k: v for k, v in item.items() if k not in ("text", "link")}}
        link = item.get("link")
        if link:
            add_hyperlink(paragraph, str(link), text, fmt)
            continue
        run = paragraph.add_run(text)
        apply_run_format(run, fmt)
        if text.strip() == "" and item.get("text") == "\n":
            run.add_break()


def add_hyperlink(paragraph, url: str, text: str, run_format: dict[str, Any] | None = None):
    """Append a real hyperlink run using an external relationship."""
    part = paragraph.part
    rel_id = part.relate_to(
        url,
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
        is_external=True,
    )
    hyperlink = parse_xml(f'<w:hyperlink {nsdecls("w", "r")} r:id="{rel_id}"/>')
    run = paragraph.add_run(text)
    apply_run_format(run, {"color": "#0563C1", "underline": True, **(run_format or {})})
    run._element.addprevious(hyperlink)
    hyperlink.append(run._element)
    return run


# ---------------------------------------------------------------------------
# Fields, page numbers, TOC
# ---------------------------------------------------------------------------

def add_field(paragraph, instruction: str, cached_text: str = ""):
    """Append a Word field (PAGE, NUMPAGES, TOC, REF...) to a paragraph."""
    run = paragraph.add_run()
    r = run._element
    r.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="begin"/>'))
    instr = parse_xml(f'<w:instrText {nsdecls("w")} xml:space="preserve">{instruction}</w:instrText>')
    r.append(instr)
    r.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="separate"/>'))
    r.append(parse_xml(f'<w:t {nsdecls("w")} xml:space="preserve">{_escape_xml(cached_text)}</w:t>'))
    r.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="end"/>'))
    return run


def _escape_xml(text: str) -> str:
    return (
        text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
        .replace('"', "&quot;")
    )


def add_page_number_text(paragraph, template: str) -> None:
    """Add a text template where ``{page}`` and ``{pages}`` become fields."""
    remaining = template
    token = re.compile(r"\{(page|pages)\}", re.IGNORECASE)
    while remaining:
        match = token.search(remaining)
        if not match:
            paragraph.add_run(remaining)
            break
        if match.start() > 0:
            paragraph.add_run(remaining[: match.start()])
        instruction = "PAGE" if match.group(1).lower() == "page" else "NUMPAGES"
        add_field(paragraph, f" {instruction} ", "1")
        remaining = remaining[match.end():]


def set_update_fields(document) -> None:
    """Ask Word to refresh fields (TOC/page numbers) when the file opens."""
    settings = document.settings.element
    existing = settings.find(qn("w:updateFields"))
    if existing is None:
        existing = parse_xml(f'<w:updateFields {nsdecls("w")} w:val="true"/>')
        settings.append(existing)


# ---------------------------------------------------------------------------
# Tables
# ---------------------------------------------------------------------------

BORDER_SIDES = ("top", "left", "bottom", "right", "insideH", "insideV")


def _table_border_xml(side: str, spec: Any) -> str:
    if spec is True:
        spec = {}
    if not isinstance(spec, dict):
        raise EngineError(f"table border {side} must be an object", "BAD_BORDER")
    style = str(spec.get("style", "single"))
    size = int(spec.get("size", 8))
    color = color_hex(spec.get("color"))
    space = int(spec.get("space", 0))
    return (
        f'<w:{side} {nsdecls("w")} w:val="{style}" w:sz="{size}" '
        f'w:space="{space}" w:color="{color}"/>'
    )


def set_table_borders(table, spec: Any) -> None:
    tblPr = table._tbl.tblPr
    existing = tblPr.find(qn("w:tblBorders"))
    if existing is not None:
        tblPr.remove(existing)
    if spec in (None, False, "none"):
        borders = parse_xml(
            f'<w:tblBorders {nsdecls("w")}>'
            f'<w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            f'<w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            f'<w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            f'<w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            f'<w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            f'<w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            f"</w:tblBorders>"
        )
        insert_ordered(tblPr, borders, TBLPR_ORDER)
        return
    if spec is True:
        spec = {"style": "single", "size": 4, "color": "auto"}
    if not isinstance(spec, dict):
        raise EngineError("table borders must be an object", "BAD_BORDER")
    default = {k: v for k, v in spec.items() if k in ("style", "size", "color", "space")}
    borders = parse_xml(f'<w:tblBorders {nsdecls("w")}/>')
    for side in BORDER_SIDES:
        side_spec = spec.get(side, default if default else None)
        if side_spec is None:
            continue
        if not isinstance(side_spec, dict):
            side_spec = {"style": str(side_spec)}
        xml = _table_border_xml(side, side_spec)
        borders.append(parse_xml(xml))
    insert_ordered(tblPr, borders, TBLPR_ORDER)


def set_cell_borders(cell, spec: Any) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    existing = tcPr.find(qn("w:tcBorders"))
    if existing is not None:
        tcPr.remove(existing)
    if spec in (None, False, "none"):
        return
    if not isinstance(spec, dict):
        raise EngineError("cell borders must be an object", "BAD_BORDER")
    borders = parse_xml(f'<w:tcBorders {nsdecls("w")}/>')
    for side in BORDER_SIDES:
        side_spec = spec.get(side)
        if side_spec is None:
            continue
        if not isinstance(side_spec, dict):
            side_spec = {"style": str(side_spec)}
        borders.append(parse_xml(_table_border_xml(side, side_spec)))
    insert_ordered(tcPr, borders, TCPR_ORDER)


def set_cell_shading(cell, fill: Any) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    existing = tcPr.find(qn("w:shd"))
    if existing is not None:
        tcPr.remove(existing)
    if fill in (None, "", "none"):
        return
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:val="clear" w:color="auto" w:fill="{color_hex(fill)}"/>')
    insert_ordered(tcPr, shd, TCPR_ORDER)


def set_cell_margins(cell, margins: dict[str, Any]) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    existing = tcPr.find(qn("w:tcMar"))
    if existing is not None:
        tcPr.remove(existing)
    if not margins:
        return
    mar = parse_xml(f'<w:tcMar {nsdecls("w")}/>')
    for side in ("top", "left", "bottom", "right"):
        if side not in margins:
            continue
        length = parse_length(margins[side], default_unit="cm")
        el = parse_xml(f'<w:{side} {nsdecls("w")} w:w="{int(length.emu / 635)}" w:type="dxa"/>')
        mar.append(el)
    insert_ordered(tcPr, mar, TCPR_ORDER)


def set_table_cell_margins(table, margins: dict[str, Any]) -> None:
    tblPr = table._tbl.tblPr
    existing = tblPr.find(qn("w:tblCellMar"))
    if existing is not None:
        tblPr.remove(existing)
    if not margins:
        return
    mar = parse_xml(f'<w:tblCellMar {nsdecls("w")}/>')
    for side in ("top", "left", "bottom", "right"):
        if side not in margins:
            continue
        length = parse_length(margins[side], default_unit="cm")
        mar.append(parse_xml(f'<w:{side} {nsdecls("w")} w:w="{int(length.emu / 635)}" w:type="dxa"/>'))
    insert_ordered(tblPr, mar, TBLPR_ORDER)


def set_repeat_table_header(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    if trPr.find(qn("w:tblHeader")) is None:
        insert_ordered(trPr, parse_xml(f'<w:tblHeader {nsdecls("w")}/>'), TRPR_ORDER)


def set_row_cant_split(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    if trPr.find(qn("w:cantSplit")) is None:
        insert_ordered(trPr, parse_xml(f'<w:cantSplit {nsdecls("w")}/>'), TRPR_ORDER)


def set_row_height(row, height: Any) -> None:
    length = parse_length(height, default_unit="cm")
    if length is not None:
        row.height = length
        row.height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST


def set_table_alignment(table, align: str) -> None:
    table.alignment = {
        "left": WD_TABLE_ALIGNMENT.LEFT,
        "center": WD_TABLE_ALIGNMENT.CENTER,
        "right": WD_TABLE_ALIGNMENT.RIGHT,
    }.get(str(align).lower(), WD_TABLE_ALIGNMENT.CENTER)


def set_table_layout_fixed(table) -> None:
    tblPr = table._tbl.tblPr
    existing = tblPr.find(qn("w:tblLayout"))
    if existing is not None:
        tblPr.remove(existing)
    insert_ordered(
        tblPr,
        parse_xml(f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>'),
        TBLPR_ORDER,
    )


def set_table_width(table, width: Any) -> None:
    length = parse_length(width, default_unit="cm")
    if length is None:
        return
    table.autofit = False
    table._tbl.tblPr.find(qn("w:tblW")) is not None and table._tbl.tblPr.remove(
        table._tbl.tblPr.find(qn("w:tblW"))
    )
    insert_ordered(
        table._tbl.tblPr,
        parse_xml(f'<w:tblW {nsdecls("w")} w:w="{int(length.emu / 635)}" w:type="dxa"/>'),
        TBLPR_ORDER,
    )


def set_column_widths(table, widths: Iterable[Any]) -> None:
    set_table_layout_fixed(table)
    for column, width in zip(table.columns, widths):
        length = parse_length(width, default_unit="cm")
        if length is None:
            continue
        column.width = length
        for cell in table.columns[list(table.columns).index(column)].cells:
            cell.width = length


# ---------------------------------------------------------------------------
# Images and styles
# ---------------------------------------------------------------------------

def image_dimensions(image_path: str | Path, width: Any = None, height: Any = None) -> tuple[Emu, Emu]:
    """Return (width, height) in EMU, preserving aspect ratio when one side is omitted."""
    from PIL import Image as PILImage

    path = Path(image_path)
    if not path.is_file():
        raise EngineError(f"image not found: {path}", "IMAGE_NOT_FOUND")
    with PILImage.open(path) as image:
        px_width, px_height = image.size
    natural_width = Emu(px_width * EMU_PER_PX)
    natural_height = Emu(px_height * EMU_PER_PX)
    requested_width = parse_length(width, default_unit="cm") if width is not None else None
    requested_height = parse_length(height, default_unit="cm") if height is not None else None
    if requested_width is None and requested_height is None:
        return natural_width, natural_height
    if requested_width is None:
        ratio = requested_height.emu / natural_height.emu
        return Emu(int(round(natural_width.emu * ratio))), requested_height
    if requested_height is None:
        ratio = requested_width.emu / natural_width.emu
        return requested_width, Emu(int(round(natural_height.emu * ratio)))
    return requested_width, requested_height


def resolve_path(value: Any, base_dir: str | Path | None) -> Path:
    if not isinstance(value, (str, Path)) or str(value).strip() == "":
        raise EngineError("a file path is required", "BAD_PATH")
    path = Path(value).expanduser()
    if not path.is_absolute():
        base = Path(base_dir) if base_dir else Path.cwd()
        path = base / path
    return path.resolve()


def ensure_style(document, name: str, *, style_type=WD_STYLE_TYPE.PARAGRAPH, base: str | None = None):
    """Return an existing style by name, creating it when absent."""
    try:
        return document.styles[name]
    except KeyError:
        style = document.styles.add_style(name, style_type)
        if base:
            try:
                style.base_style = document.styles[base]
            except KeyError:
                pass
        return style


def apply_style_spec(document, style, spec: dict[str, Any]) -> None:
    """Apply a Word Forge style object (font/paragraph keys) to a docx style."""
    if not isinstance(spec, dict):
        raise EngineError("style specification must be an object", "BAD_STYLE")
    if "baseOn" in spec or "basedOn" in spec:
        base_name = spec.get("basedOn", spec.get("baseOn"))
        if base_name:
            try:
                style.base_style = document.styles[str(base_name)]
            except KeyError:
                raise EngineError(f"unknown base style {base_name!r}", "BAD_STYLE")
    if "next" in spec and style.type == WD_STYLE_TYPE.PARAGRAPH:
        try:
            style.next_paragraph_style = document.styles[str(spec["next"])]
        except KeyError:
            raise EngineError(f"unknown next style {spec['next']!r}", "BAD_STYLE")
    if "quick" in spec:
        style.quick_style = set_bool(spec["quick"])

    font = style.font
    if "font" in spec:
        value = spec["font"]
        if isinstance(value, dict):
            if value.get("latin") or value.get("ascii"):
                font.name = str(value.get("latin") or value.get("ascii"))
            east = value.get("eastAsia")
            if east:
                rPr = style.element.get_or_add_rPr()
                rFonts = rPr.find(qn("w:rFonts"))
                if rFonts is None:
                    rFonts = get_or_add_ordered(rPr, "w:rFonts", RPR_ORDER)
                rFonts.set(qn("w:eastAsia"), str(east))
        else:
            font.name = str(value)
    if "eastAsiaFont" in spec:
        rPr = style.element.get_or_add_rPr()
        rFonts = rPr.find(qn("w:rFonts"))
        if rFonts is None:
            rFonts = get_or_add_ordered(rPr, "w:rFonts", RPR_ORDER)
        rFonts.set(qn("w:eastAsia"), str(spec["eastAsiaFont"]))
    if "size" in spec:
        size = parse_font_size(spec["size"])
        if size is not None:
            font.size = size
    for key, attr in (("bold", "bold"), ("italic", "italic"), ("strike", "strike"), ("smallCaps", "small_caps"), ("allCaps", "all_caps")):
        if key in spec:
            setattr(font, attr, set_bool(spec[key]))
    if "underline" in spec:
        value = spec["underline"]
        font.underline = UNDERLINE.get(str(value).lower()) if isinstance(value, str) else set_bool(value)
    if "color" in spec:
        color = parse_color(spec["color"])
        if color is not None:
            font.color.rgb = color
    if "highlight" in spec:
        key = str(spec["highlight"]).lower()
        if key in HIGHLIGHT:
            font.highlight_color = HIGHLIGHT[key]

    fmt_spec = spec.get("format") or spec.get("paragraph")
    if isinstance(fmt_spec, dict):
        # Style paragraph formatting shares the paragraph-format vocabulary; build
        # a throwaway paragraph to reuse the exact same application logic.
        tmp = document.add_paragraph()
        apply_paragraph_format(tmp, fmt_spec)
        style.element.get_or_add_pPr()
        for child in list(tmp._p.pPr):
            style.element.pPr.append(child)
        tmp._p.getparent().remove(tmp._p)


def style_font_size(document, style_name: str | None) -> float | None:
    if not style_name:
        return None
    try:
        style = document.styles[style_name]
    except KeyError:
        return None
    if style.font.size is not None:
        return round(style.font.size.pt, 2)
    if style.base_style is not None and style.base_style is not style:
        return style_font_size(document, style.base_style.name)
    return None


# ---------------------------------------------------------------------------
# Document properties and metadata
# ---------------------------------------------------------------------------

def set_document_properties(document, props: dict[str, Any] | None) -> None:
    if not props:
        return
    core = document.core_properties
    mapping = {
        "title": "title",
        "subject": "subject",
        "author": "author",
        "keywords": "keywords",
        "comments": "comments",
        "description": "comments",
        "category": "category",
        "lastModifiedBy": "last_modified_by",
        "last_modified_by": "last_modified_by",
        "revision": "revision",
        "language": "language",
        "identifier": "identifier",
    }
    for key, attr in mapping.items():
        if key in props and props[key] is not None:
            setattr(core, attr, props[key])


def docx_app_properties(path: str | Path) -> dict[str, Any]:
    """Read Word's cached statistics (pages/words/characters) from docProps/app.xml."""
    result: dict[str, Any] = {}
    try:
        with zipfile.ZipFile(path) as archive:
            if "docProps/app.xml" not in archive.namelist():
                return result
            xml = archive.read("docProps/app.xml")
    except (OSError, zipfile.BadZipFile):
        return result
    try:
        root = parse_xml(xml)
    except Exception:
        return result
    for child in root:
        tag = str(child.tag).rsplit("}", 1)[-1]
        if tag in ("Pages", "Words", "Characters", "Paragraphs", "Lines", "Company"):
            try:
                result[tag.lower()] = int(child.text) if child.text and child.text.strip().isdigit() else child.text
            except (TypeError, ValueError):
                result[tag.lower()] = child.text
    return result


# ---------------------------------------------------------------------------
# Body traversal and misc
# ---------------------------------------------------------------------------

def iter_body_blocks(document):
    """Yield ``(kind, element)`` for body paragraphs and tables, in order."""
    body = document.element.body
    for child in body.iterchildren():
        tag = child.tag
        if tag == qn("w:p"):
            yield "paragraph", child
        elif tag == qn("w:tbl"):
            yield "table", child


def body_paragraph_elements(document) -> list:
    return [element for kind, element in iter_body_blocks(document) if kind == "paragraph"]


def body_table_elements(document) -> list:
    return [element for kind, element in iter_body_blocks(document) if kind == "table"]


def paragraph_has_field(element, field_name: str | None = None) -> bool:
    for instr in element.iter(qn("w:instrText")):
        text = instr.text or ""
        if field_name is None or field_name.upper() in text.upper():
            return True
    return False


def paragraph_has_math(element) -> bool:
    return element.find(".//" + qn("m:oMath")) is not None


def paragraph_page_break_before(element) -> bool:
    pPr = element.find(qn("w:pPr"))
    if pPr is None:
        return False
    value = pPr.find(qn("w:pageBreakBefore"))
    if value is None:
        return False
    return value.get(qn("w:val"), "true") not in ("false", "0")


def clear_paragraph(paragraph) -> None:
    """Remove every run/field from a paragraph while keeping its properties."""
    p = paragraph._p
    for child in list(p):
        if child.tag != qn("w:pPr"):
            p.remove(child)


def element_text(element) -> str:
    """Collect visible text from a paragraph-like element (runs, fields, math)."""
    parts: list[str] = []
    for node in element.iter():
        tag = node.tag
        if tag == qn("w:t") or tag == qn("m:t"):
            parts.append(node.text or "")
        elif tag == qn("w:tab"):
            parts.append("\t")
        elif tag == qn("w:br"):
            parts.append("\n")
    return "".join(parts)


def emit(result: dict[str, Any]) -> None:
    print(json.dumps(result, ensure_ascii=False, default=str))


def read_request() -> dict[str, Any]:
    import sys

    raw = sys.stdin.read()
    if not raw.strip():
        raise EngineError("no JSON request on stdin", "BAD_REQUEST")
    try:
        request = json.loads(raw)
    except json.JSONDecodeError as error:
        raise EngineError(f"invalid JSON request: {error}", "BAD_REQUEST")
    if not isinstance(request, dict):
        raise EngineError("JSON request must be an object", "BAD_REQUEST")
    return request
