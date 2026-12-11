"""Geometry analysis for Word-generated PDFs.

The PDF is a vector document: text runs carry exact positions and font sizes,
table borders are thin filled rectangles, and images are placed through the
current transformation matrix.  This module extracts that geometry with pypdf
content-stream visitors and derives layout facts text-only verification cannot
see: body margins, per-line alignment, first-line indents, line gaps, text
overlap, page overflow, table grids and image placements.

It does not judge colours, glyph shapes, formula rendering or aesthetics; use
raster screenshots or a human reading the PDF for those.
"""

from __future__ import annotations

import re
from collections import Counter
from typing import Any

_CJK = re.compile(r"[\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff]")
_WORD = re.compile(r"[A-Za-z0-9]+")
_IDENTITY = (1.0, 0.0, 0.0, 1.0, 0.0, 0.0)
_PAINT_OPS = {"f", "f*", "F", "S", "s", "B", "b", "B*", "b*"}
_CLIP_OPS = {"W", "W*"}


def _mul(a, b):
    return (
        a[0] * b[0] + a[2] * b[1], a[1] * b[0] + a[3] * b[1],
        a[0] * b[2] + a[2] * b[3], a[1] * b[2] + a[3] * b[3],
        a[0] * b[4] + a[2] * b[5] + a[4], a[1] * b[4] + a[3] * b[5] + a[5],
    )


def _apply(matrix, x, y):
    return (matrix[0] * x + matrix[2] * y + matrix[4], matrix[1] * x + matrix[3] * y + matrix[5])


def estimate_text_width(text: str, size: float) -> float:
    cjk = len(_CJK.findall(text))
    spaces = text.count(" ")
    latin = len(_WORD.findall(text))
    narrow = sum(text.count(char) for char in ".,:;'`|·…")
    other = max(0, len(text) - cjk - spaces - narrow - sum(len(word) for word in _WORD.findall(text)))
    return cjk * size + latin * size * 0.52 + spaces * size * 0.28 + narrow * size * 0.28 + other * size * 0.45


def _dot_ratio(text: str) -> float:
    if not text:
        return 0.0
    return sum(1 for char in text if char in ".·…") / len(text)


def _overlap(a, b) -> float:
    width = max(0.0, min(a[2], b[2]) - max(a[0], b[0]))
    height = max(0.0, min(a[3], b[3]) - max(a[1], b[1]))
    return width * height


def _area(box) -> float:
    return max(0.0, box[2] - box[0]) * max(0.0, box[3] - box[1])


def inspect_page(page) -> dict[str, Any]:
    """Extract text runs, painted rectangles and image placements from one page."""
    width = float(page.mediabox.width)
    height = float(page.mediabox.height)
    spans: list[dict[str, Any]] = []
    rectangles: list[tuple[float, float, float, float]] = []
    images: list[dict[str, Any]] = []
    ctm = _IDENTITY
    stack: list[tuple] = []
    pending: list[tuple] = []

    def visitor_operand_before(operator, operands, cm, tm):
        nonlocal ctm, pending
        op = operator.decode() if isinstance(operator, bytes) else operator
        if op == "q":
            stack.append(ctm)
        elif op == "Q":
            ctm = stack.pop() if stack else _IDENTITY
        elif op == "cm" and len(operands) >= 6:
            ctm = _mul(tuple(float(value) for value in operands[:6]), ctm)
        elif op == "re" and len(operands) >= 4:
            x, y, w, h = (float(value) for value in operands[:4])
            if w < 0:
                x, w = x + w, -w
            if h < 0:
                y, h = y + h, -h
            pending.append((x, y, w, h, ctm, False))
        elif op in _CLIP_OPS:
            pending = [(x, y, w, h, matrix, True) for x, y, w, h, matrix, _ in pending]
        elif op in _PAINT_OPS:
            for x, y, w, h, matrix, clip in pending:
                if clip:
                    continue
                x1, y1 = _apply(matrix, x, y)
                x2, y2 = _apply(matrix, x + w, y + h)
                rectangles.append((min(x1, x2), min(y1, y2), abs(x2 - x1), abs(y2 - y1)))
            pending = []
        elif op == "n":
            pending = []
        elif op == "Do" and operands:
            x1, y1 = _apply(ctm, 0.0, 0.0)
            x2, y2 = _apply(ctm, 1.0, 1.0)
            name = operands[0]
            if isinstance(name, bytes):
                name = name.decode("latin-1")
            images.append({
                "x": round(min(x1, x2), 1), "y": round(min(y1, y2), 1),
                "width": round(abs(x2 - x1), 1), "height": round(abs(y2 - y1), 1),
                "name": str(name),
            })

    def visitor_text(text, cm, tm, font_dict, font_size):
        if not text or not text.strip():
            return
        matrix = _mul(tuple(float(value) for value in cm), tuple(float(value) for value in tm))
        x, y = _apply(matrix, 0.0, 0.0)
        size = abs(float(font_size)) or 10.0
        spans.append({"text": text.strip(), "x": round(x, 2), "y": round(y, 2),
                      "size": round(size, 2), "width": round(estimate_text_width(text, size), 2)})

    try:
        page.extract_text(visitor_operand_before=visitor_operand_before, visitor_text=visitor_text)
    except Exception:  # noqa: BLE001 - degrade instead of crashing verification
        pass
    return {"width": width, "height": height, "spans": spans, "rectangles": rectangles, "images": images}


def _group_lines(spans: list[dict[str, Any]], tolerance: float = 1.6) -> list[dict[str, Any]]:
    ordered = sorted(spans, key=lambda span: (-span["y"], span["x"]))
    lines: list[dict[str, Any]] = []
    for span in ordered:
        if lines and abs(lines[-1]["y"] - span["y"]) <= tolerance:
            line = lines[-1]
            line["x1"] = min(line["x1"], span["x"])
            line["x2"] = max(line["x2"], span["x"] + span["width"])
            line["size"] = max(line["size"], span["size"])
            line["spans"].append(span)
            line["text"] += span["text"]
        else:
            lines.append({"y": span["y"], "x1": span["x"], "x2": span["x"] + span["width"],
                          "size": span["size"], "spans": [span], "text": span["text"]})
    for line in lines:
        line["x1"] = round(line["x1"], 1)
        line["x2"] = round(line["x2"], 1)
        line["size"] = round(line["size"], 1)
    return lines


def _classify_alignment(line, left: float, right: float, tolerance: float) -> str:
    left_gap = line["x1"] - left
    right_gap = right - line["x2"]
    if abs(left_gap) <= tolerance and abs(right_gap) <= tolerance:
        return "full"
    if abs(left_gap) <= tolerance:
        return "left"
    if abs(right_gap) <= tolerance:
        return "right"
    if abs(left_gap - right_gap) <= tolerance:
        return "center"
    return "left"


def _blocks(lines: list[dict[str, Any]]) -> list[list[dict[str, Any]]]:
    blocks: list[list[dict[str, Any]]] = []
    for line in lines:
        if blocks:
            previous = blocks[-1][-1]
            if previous["y"] - line["y"] <= max(2.4 * max(previous["size"], line["size"]), 6.0):
                blocks[-1].append(line)
                continue
        blocks.append([line])
    return blocks


def _cluster(values: list[float], tolerance: float = 1.6) -> list[float]:
    clusters: list[float] = []
    for value in sorted(values):
        if clusters and abs(value - clusters[-1]) <= tolerance:
            continue
        clusters.append(value)
    return clusters


def _detect_tables(rectangles, page_width: float) -> list[dict[str, Any]]:
    horizontal = [(x, y, w, h) for x, y, w, h in rectangles if h <= 3.5 and w >= 4]
    vertical = [(x, y, w, h) for x, y, w, h in rectangles if w <= 3.5 and h >= 8]
    if len(horizontal) < 2 or len(vertical) < 2:
        return []
    vertical_x = _cluster([x + w / 2 for x, _y, w, _h in vertical], 2.0)
    if len(vertical_x) < 2:
        return []
    left, right = min(vertical_x), max(vertical_x)
    if right - left < page_width * 0.15:
        return []
    # Vertical border segments define the table's vertical extent; horizontal
    # borders are then only counted inside that band (paragraph rules and
    # horizontal rules must not inflate the table height).
    top = max(y + h for _x, y, _w, h in vertical)
    bottom = min(y for _x, y, _w, _h in vertical)
    if top - bottom < 10:
        return []
    horizontal_y = _cluster([y + h / 2 for _x, y, _w, h in horizontal], 2.0)
    inside_h = [y for y in horizontal_y if bottom - 2 <= y <= top + 2]
    inside_v = [x for x in vertical_x if left - 2 <= x <= right + 2]
    if len(inside_h) < 2 or len(inside_v) < 2:
        return []
    return [{"x": round(left, 1), "y": round(bottom, 1), "width": round(right - left, 1),
             "height": round(top - bottom, 1), "rows": len(inside_h) - 1,
             "columns": len(inside_v) - 1, "approximate": True}]


def analyze_page(geometry: dict[str, Any], section: dict[str, Any] | None,
                 tolerance: float = 3.0) -> dict[str, Any]:
    width, height = geometry["width"], geometry["height"]
    spans, rectangles, images = geometry["spans"], geometry["rectangles"], geometry["images"]
    table_regions = _detect_tables(rectangles, width)
    table_boxes = [(table["x"], table["y"], table["x"] + table["width"], table["y"] + table["height"])
                   for table in table_regions]

    def in_table(span) -> bool:
        x, y = span["x"], span["y"]
        return any(box[0] <= x <= box[2] and box[1] <= y <= box[3] for box in table_boxes)

    margins = (section or {}).get("marginsCm") or {}
    left = float(margins.get("left", 0.0)) * 72 / 2.54
    right = width - float(margins.get("right", 0.0)) * 72 / 2.54
    top_margin = float(margins.get("top", 0.0)) * 72 / 2.54
    bottom_margin = float(margins.get("bottom", 0.0)) * 72 / 2.54
    body_spans = [span for span in spans if bottom_margin < span["y"] < height - top_margin] if section else list(spans)
    body_spans = [span for span in body_spans if not in_table(span)]
    lines = _group_lines(body_spans)
    lines = [line for line in lines if _dot_ratio(line.get("text", "")) < 0.6]
    blocks = _blocks(lines)
    issues: list[dict[str, Any]] = []
    margin_tolerance = max(tolerance, 6.0)
    body_left = min((line["x1"] for line in lines), default=None)
    body_right = max((line["x2"] for line in lines), default=None)
    if section is not None and lines:
        if left > 0 and body_left is not None and body_left < left - margin_tolerance:
            issues.append({"kind": "contentLeftMargin", "severity": "error",
                           "detail": f"body text starts at {body_left:.1f}pt, left margin is {left:.1f}pt"})
        if right < width and body_right is not None and body_right > right + margin_tolerance:
            issues.append({"kind": "contentRightMargin", "severity": "error",
                           "detail": f"body text ends at {body_right:.1f}pt, right margin is {right:.1f}pt"})
    if section is not None:
        for table in table_regions:
            if table["x"] < left - margin_tolerance or table["x"] + table["width"] > right + margin_tolerance:
                issues.append({"kind": "tableOutsideMargins", "severity": "warning",
                               "detail": (f"table spans {table['x']:.0f}-{table['x'] + table['width']:.0f}pt, "
                                          f"text margins are {left:.0f}-{right:.0f}pt")})
    for span in spans:
        if in_table(span) or _dot_ratio(span["text"]) >= 0.6:
            continue
        if span["x"] < -tolerance or span["x"] + span["width"] > width + tolerance:
            issues.append({"kind": "textOutsidePage", "severity": "error",
                           "detail": f"text {span['text'][:20]!r} spills outside the page"})
            break
    for image in images:
        if image["x"] < -tolerance or image["x"] + image["width"] > width + tolerance \
                or image["y"] < -tolerance or image["y"] + image["height"] > height + tolerance:
            issues.append({"kind": "imageOutsidePage", "severity": "error",
                           "detail": f"image at ({image['x']:.0f},{image['y']:.0f}) leaves the page"})
            break

    def block_box(block):
        return (
            min(line["x1"] for line in block),
            min(line["y"] for line in block),
            max(line["x2"] for line in block),
            max(line["y"] + line["size"] for line in block),
        )

    text_blocks = []
    for block in blocks:
        chars = sum(sum(len(span["text"]) for span in line["spans"]) for line in block)
        if len(block) >= 2 and chars >= 15:
            box = block_box(block)
            zz = {"box": box, "chars": chars}
            text_blocks.append(zz)
    block_overlaps = 0
    for index, first in enumerate(text_blocks):
        for second in text_blocks[index + 1:]:
            inter = _overlap(first["box"], second["box"])
            if inter > 0.25 * min(_area(first["box"]), _area(second["box"])) and inter > 4.0:
                block_overlaps += 1
    if block_overlaps:
        issues.append({"kind": "textOverlap", "severity": "error",
                       "detail": f"{block_overlaps} pair(s) of multi-line text blocks overlap"})

    alignments = Counter(_classify_alignment(line, left or 0.0, right or width, tolerance) for line in lines)
    gaps = [upper["y"] - lower["y"] for block in blocks for upper, lower in zip(block, block[1:]) if upper["y"] > lower["y"]]
    first_line_indents = 0
    for block in blocks:
        if len(block) < 2:
            continue
        block_left = min(line["x1"] for line in block)
        if block[0]["x1"] - block_left > 5.0:
            first_line_indents += 1
    return {
        "widthPt": round(width, 1), "heightPt": round(height, 1),
        "lines": len(lines), "blocks": len(blocks),
        "bodyMarginsPt": {
            "left": round(body_left, 1) if body_left is not None else None,
            "right": round(width - body_right, 1) if body_right is not None else None,
            "top": round(height - max((line["y"] + line["size"] for line in lines), default=height), 1) if lines else None,
            "bottom": round(min((line["y"] for line in lines), default=0.0), 1) if lines else None,
        },
        "alignment": dict(alignments),
        "medianLineGapPt": round(sorted(gaps)[len(gaps) // 2], 1) if gaps else None,
        "firstLineIndents": first_line_indents,
        "tables": table_regions[:10],
        "images": images[:10],
        "rectangleCount": len(rectangles),
        "issues": issues[:10],
    }


def _matching_section(geometry: dict[str, Any], sections: list[dict[str, Any]]) -> dict[str, Any] | None:
    width_cm = round(geometry["width"] * 2.54 / 72, 1)
    height_cm = round(geometry["height"] * 2.54 / 72, 1)
    for section in sections:
        try:
            if abs(float(section.get("pageWidthCm", 0)) - width_cm) <= 0.2 \
                    and abs(float(section.get("pageHeightCm", 0)) - height_cm) <= 0.2:
                return section
        except (TypeError, ValueError):
            continue
    return None


def analyze_document(page_geometries: dict[int, dict[str, Any]], sections: list[dict[str, Any]],
                     detail_pages: list[int], tolerance: float = 3.0) -> dict[str, Any]:
    """Analyze every supplied page; return detail summaries for requested pages."""
    pages_detail: dict[int, dict[str, Any]] = {}
    issues: list[dict[str, Any]] = []
    tables = images = 0
    for number, geometry in page_geometries.items():
        analysis = analyze_page(geometry, _matching_section(geometry, sections), tolerance)
        pages_detail[number] = analysis
        tables += len(analysis["tables"])
        images += len(analysis["images"])
        for issue in analysis["issues"]:
            issues.append({"page": number, **issue})
    return {
        "ok": not any(issue["severity"] == "error" for issue in issues),
        "issues": issues[:50],
        "pages": {number: pages_detail[number] for number in detail_pages if number in pages_detail},
        "summary": {
            "pagesAnalyzed": len(page_geometries),
            "tablesDetected": tables,
            "imagesDetected": images,
            "errorIssues": sum(1 for issue in issues if issue["severity"] == "error"),
            "warningIssues": sum(1 for issue in issues if issue["severity"] == "warning"),
        },
    }
