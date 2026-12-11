"""Direct PDF verification for Word Forge.

Instead of rasterising the exported PDF into page screenshots, this module
reads the PDF itself (``pypdf``) and reports machine-checkable facts:

- page count and per-page size / orientation in cm,
- per-page extracted text (bounded) with character counts,
- fonts and image XObjects used per page,
- whether expected strings occur, and on which pages,
- whether the table-of-contents entries point at the correct pages,
- whether every body paragraph from the DOCX can be found in the PDF text,
- a rough token estimate that compares text inspection with screenshot
  inspection for the same document.

It answers "did the content survive the layout?" cheaply.  It cannot judge
visual quality (spacing, glyph shape, line weight); that still needs a rendered
page or a human looking at the PDF.
"""

from __future__ import annotations

import math
import re
import sys
from pathlib import Path
from typing import Any

from common import EngineError, resolve_path

_VENDOR_CANDIDATES = (
    Path(__file__).resolve().parent / "_vendor",
    Path(__file__).resolve().parent.parent / "tests" / "out" / "vendor",
)


def _import_pypdf():
    for candidate in _VENDOR_CANDIDATES:
        if candidate.is_dir() and str(candidate) not in sys.path:
            sys.path.insert(0, str(candidate))
    try:
        import pypdf  # type: ignore

        return pypdf
    except ImportError as error:  # pragma: no cover - environment-dependent
        raise EngineError(
            "pypdf is not available; direct PDF verification needs it",
            "PDF_PARSER_UNAVAILABLE",
            hint=(
                "install pypdf into engine/_vendor (pip install --target engine/_vendor pypdf) "
                "or make it importable by the engine interpreter"
            ),
        ) from error


_CJK = re.compile(r"[\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff]")
_WORD = re.compile(r"[A-Za-z0-9]+")
_TOC_LINE = re.compile(r"(.{2,90}?)\s*[.·…]{3,}\s*(\d{1,4})\s*$", re.MULTILINE)
_SENTENCE_SPLIT = re.compile(r"\s+")


def _cm(points: float) -> float:
    return round(points * 2.54 / 72.0, 2)


def _normalize(text: str) -> str:
    text = text.replace("\u00a0", " ").replace("\u3000", " ")
    text = text.replace("\r", " ")
    return re.sub(r"\s+", " ", text).strip()


def _compact(text: str) -> str:
    """Remove all whitespace for CJK-friendly substring checks."""
    return re.sub(r"\s+", "", text)


def estimate_tokens(text: str) -> int:
    """Rough token estimate: one per CJK char, one per four Latin/digit chars."""
    cjk = len(_CJK.findall(text))
    latin = len(_WORD.findall(text))
    other = max(0, len(text) - cjk - sum(len(word) for word in _WORD.findall(text)))
    return cjk + math.ceil(latin * 0.75) + math.ceil(other / 2)


def estimate_image_tokens(width_px: int, height_px: int, patch: int = 28) -> int:
    """Common patch-based VLM estimate for one screenshot."""
    return math.ceil(width_px / patch) * math.ceil(height_px / patch)


def _page_fonts(page, pypdf_module) -> list[str]:
    fonts: list[str] = []
    try:
        resources = page.get("/Resources")
        if resources is None:
            resources = page.get("/Resources", {})
        font_dict = resources.get("/Font") if resources is not None else None
        if font_dict is None:
            return fonts
        for name in font_dict:
            font = font_dict[name]
            base = font.get("/BaseFont") if font is not None else None
            if base:
                value = str(base)
                if value not in fonts:
                    fonts.append(value)
    except Exception:  # noqa: BLE001 - malformed PDF internals must not fail verification
        pass
    return fonts


def _page_image_count(page) -> int:
    count = 0
    try:
        resources = page.get("/Resources")
        xobjects = resources.get("/XObject") if resources is not None else None
        if xobjects is None:
            return 0
        for name in xobjects:
            obj = xobjects[name]
            if obj is not None and str(obj.get("/Subtype")) == "/Image":
                count += 1
    except Exception:  # noqa: BLE001
        pass
    return count


def _toc_entries_from_outline(page_texts: dict[int, str], outline: list[dict[str, Any]],
                              page_count: int) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    """Match DOCX headings against TOC dot-leader lines extracted from the PDF.

    PDF text extraction drops visual line boundaries, so a plain line regex can
    merge two entries.  Matching the known heading text followed by a dot leader
    is robust; the page number after the leader is then verified against the
    page that actually contains that heading.
    """
    entries: list[dict[str, Any]] = []
    mismatches: list[dict[str, Any]] = []
    for item in outline:
        title = str(item.get("text", "")).strip()
        if not title:
            continue
        title_compact = _compact(title)
        targets: list[int] = []
        for number, text in page_texts.items():
            pattern = re.escape(title_compact) + r"[.·…]{3,}(\d{1,3})"
            for match in re.finditer(pattern, _compact(text)):
                target = int(match.group(1))
                if 1 <= target <= page_count and target not in targets:
                    targets.append(target)
        for target in sorted(targets):
            found = title_compact in _compact(page_texts.get(target, ""))
            entry = {"title": title, "targetPage": target, "found": found}
            entries.append(entry)
            if not found:
                mismatches.append(entry)
    return entries, mismatches


def _read_docx_structure(docx_path: Path) -> dict[str, Any] | None:
    """Reuse the read engine for DOCX text/section facts used as expectations."""
    try:
        from read import read_document
    except ImportError:  # pragma: no cover
        return None
    try:
        return read_document({"path": str(docx_path), "format": "json", "include": {"runs": False, "styles": False}})
    except Exception:  # noqa: BLE001 - comparison degrades to PDF-only checks
        return None


def verify_pdf(request: dict) -> dict:
    pypdf = _import_pypdf()
    base_dir = request.get("baseDir")
    path = resolve_path(request.get("path"), base_dir)
    if not path.is_file():
        raise EngineError(f"PDF not found: {path}", "FILE_NOT_FOUND")
    if path.suffix.lower() != ".pdf":
        raise EngineError("verify expects a .pdf file", "NOT_PDF")
    with path.open("rb") as handle:
        if handle.read(5) != b"%PDF-":
            raise EngineError(f"not a valid PDF (missing %PDF- header): {path}", "PDF_INVALID")

    reader = pypdf.PdfReader(str(path))
    total_pages = len(reader.pages)
    pages_requested = request.get("pages")
    max_chars = int(request.get("maxCharsPerPage", 800))
    include_text = request.get("includeText", True) is not False
    selected: list[int]
    if isinstance(pages_requested, list) and pages_requested:
        selected = sorted({int(page) for page in pages_requested if 1 <= int(page) <= total_pages})
        if not selected:
            raise EngineError("no valid pages selected", "BAD_PAGES")
        page_subset = True
    else:
        selected = list(range(1, total_pages + 1))
        page_subset = False

    expect = request.get("expect") or []
    expect_scope = request.get("expectScope")
    if expect_scope not in ("all", "selected"):
        # Page-scoped by default when the caller asked for specific pages.
        expect_scope = "selected" if page_subset else "all"
    docx_path_request = request.get("docx")
    # Cross-document checks (DOCX text coverage, TOC page numbers) need the whole
    # PDF text even when only a few pages are returned as details.
    need_all_text = bool(docx_path_request) or (bool(expect) and expect_scope == "all") or not page_subset

    # Page geometry is cheap for every page (mediabox only): report the whole
    # document's size layout even for a single-page detail request.
    all_sizes: dict[tuple[float, float], list[int]] = {}
    for number, page in enumerate(reader.pages, start=1):
        box = page.mediabox
        key = (_cm(float(box.width)), _cm(float(box.height)))
        all_sizes.setdefault(key, []).append(number)

    page_texts: dict[int, str] = {}

    def _extract_text(number: int) -> str:
        text = reader.pages[number - 1].extract_text() or ""
        return _normalize(text)

    for number in range(1, total_pages + 1) if need_all_text else selected:
        page_texts[number] = _extract_text(number)
    for number in selected:
        page_texts.setdefault(number, _extract_text(number))

    page_infos: list[dict[str, Any]] = []
    for number in selected:
        page = reader.pages[number - 1]
        box = page.mediabox
        width_cm = _cm(float(box.width))
        height_cm = _cm(float(box.height))
        normalized = page_texts[number]
        page_infos.append({
            "page": number,
            "widthCm": width_cm,
            "heightCm": height_cm,
            "orientation": "landscape" if width_cm > height_cm else "portrait",
            "textChars": len(normalized),
            "textPreview": normalized[:max_chars] if include_text else "",
            "textTruncated": include_text and len(normalized) > max_chars,
            "fonts": _page_fonts(page, pypdf),
            "imageCount": _page_image_count(page),
        })

    check_page_texts = page_texts if need_all_text else {number: page_texts[number] for number in selected}
    full_text = _compact(" ".join(check_page_texts[number] for number in sorted(check_page_texts)))

    # --- geometry extraction -------------------------------------------------
    layout_enabled = request.get("layout", True) is not False
    layout_tolerance = float(request.get("layoutTolerancePt", 3.0))
    geometries: dict[int, dict[str, Any]] = {}
    if layout_enabled:
        import pdf_layout

        # Geometry is cheap compared with rendering; document-level table/image
        # checks need every page, while a page-scoped request without a DOCX only
        # needs the selected pages.
        geometry_pages = list(range(1, total_pages + 1)) if docx_path_request else selected
        geometries = {number: pdf_layout.inspect_page(reader.pages[number - 1]) for number in geometry_pages}
    docx_sections: list[dict[str, Any]] = []
    docx_table_count: int | None = None
    docx_image_count: int | None = None

    # --- expectation checks -------------------------------------------------
    checks: dict[str, Any] = {}
    if isinstance(expect, list) and expect:
        scope_texts = check_page_texts if expect_scope == "all" else {number: page_texts[number] for number in selected}
        found: dict[str, list[int]] = {}
        missing: list[str] = []
        for needle in expect:
            needle_text = str(needle)
            needle_compact = _compact(needle_text)
            matches = [number for number, text in scope_texts.items() if needle_compact in _compact(text)]
            if matches:
                found[needle_text] = matches
            else:
                missing.append(needle_text)
        checks["expect"] = {"found": found, "missing": missing, "scope": expect_scope, "ok": not missing}

    expected_page_count = request.get("expectPageCount")
    if expected_page_count is not None:
        checks["pageCount"] = {
            "expected": int(expected_page_count),
            "actual": len(reader.pages),
            "ok": int(expected_page_count) == len(reader.pages),
        }

    # --- table of contents page numbers ------------------------------------
    toc_results: list[dict[str, Any]] = []
    toc_mismatches: list[dict[str, Any]] = []

    # --- DOCX cross-check ---------------------------------------------------
    docx_path_request = request.get("docx")
    if docx_path_request:
        docx_path = resolve_path(docx_path_request, base_dir)
        if not docx_path.is_file():
            raise EngineError(f"DOCX not found: {docx_path}", "FILE_NOT_FOUND")
        docx = _read_docx_structure(docx_path)
        if docx is not None:
            docx_sections = docx.get("sections", []) or []
            docx_table_count = len(docx.get("tables", []) or [])
            docx_image_count = len(docx.get("images", []) or [])
            missing_texts: list[str] = []
            compared = 0
            for paragraph in docx.get("paragraphs", []):
                text = _compact(str(paragraph.get("text", "")))
                if len(text) < 4 or paragraph.get("hasMath") or paragraph.get("hasImage"):
                    continue
                # Field placeholders (TOC cached text) are replaced by Word during
                # export and must not count as missing body text.
                if "更新域" in text or "F9" in text:
                    continue
                compared += 1
                if text not in full_text:
                    missing_texts.append(text[:80])
            checks["docxText"] = {
                "docx": str(docx_path),
                "comparedParagraphs": compared,
                "missing": missing_texts[:20],
                "missingCount": len(missing_texts),
                "ok": len(missing_texts) == 0,
            }
            docx_sizes = []
            for section in docx.get("sections", []):
                width = float(section.get("pageWidthCm", 0))
                height = float(section.get("pageHeightCm", 0))
                if width > 0 and height > 0:
                    docx_sizes.append((round(width, 1), round(height, 1)))
            actual_sizes = {key: value for key, value in all_sizes.items()}
            size_ok = True
            matched: dict[str, list[int]] = {}
            for width, height in docx_sizes:
                hit = None
                for (page_w, page_h), numbers in actual_sizes.items():
                    if abs(page_w - width) <= 0.3 and abs(page_h - height) <= 0.3:
                        hit = numbers
                        break
                if hit is None:
                    size_ok = False
                else:
                    matched[f"{width}x{height}cm"] = hit
            checks["pageSizes"] = {
                "docx": [f"{width}x{height}cm" for width, height in docx_sizes],
                "pdf": {f"{w}x{h}cm": numbers for (w, h), numbers in actual_sizes.items()},
                "matched": matched,
                "ok": size_ok,
            }
            outline = docx.get("outline", []) or []
            checks["docxOutline"] = [
                {"level": entry.get("level"), "text": entry.get("text"), "paragraph": entry.get("paragraph")}
                for entry in outline[:100]
            ]
            toc_results, toc_mismatches = _toc_entries_from_outline(page_texts, outline[:200], len(reader.pages))
            checks["toc"] = {
                "entries": toc_results[:200],
                "mismatches": toc_mismatches[:50],
                "ok": not toc_mismatches,
            }

    # --- layout geometry ----------------------------------------------------
    if layout_enabled and geometries:
        import pdf_layout

        layout = pdf_layout.analyze_document(geometries, docx_sections, selected, layout_tolerance)
        if docx_table_count is not None and layout["summary"]["tablesDetected"] != docx_table_count:
            layout["issues"].append({
                "page": 0, "kind": "tableCountMismatch", "severity": "warning",
                "detail": (
                    f"DOCX has {docx_table_count} table(s), PDF geometry detected "
                    f"{layout['summary']['tablesDetected']}; borderless or heavily merged tables "
                    "can be under-detected"
                ),
            })
        if docx_image_count is not None and layout["summary"]["imagesDetected"] != docx_image_count:
            layout["issues"].append({
                "page": 0, "kind": "imageCountMismatch", "severity": "warning",
                "detail": (
                    f"DOCX has {docx_image_count} image(s), PDF geometry detected "
                    f"{layout['summary']['imagesDetected']}"
                ),
            })
        layout["ok"] = not any(issue["severity"] == "error" for issue in layout["issues"])
        checks["layout"] = {
            "ok": layout["ok"],
            "issues": layout["issues"][:40],
            "summary": layout["summary"],
            "tolerancePt": layout_tolerance,
        }
        for info in page_infos:
            if info["page"] in layout["pages"]:
                info["layout"] = layout["pages"][info["page"]]

    # --- token comparison ---------------------------------------------------
    render_widths = request.get("tokenWidths") or [1200, 2400]
    first = page_infos[0]
    page_aspect = first["heightCm"] / first["widthCm"] if first["widthCm"] else 1.414
    image_estimates = []
    for width_px in render_widths:
        width_px = int(width_px)
        height_px = int(round(width_px * page_aspect))
        image_estimates.append({
            "widthPx": width_px,
            "heightPx": height_px,
            "tokensPerPage": estimate_image_tokens(width_px, height_px),
            "tokensAllPages": estimate_image_tokens(width_px, height_px) * len(page_infos),
        })
    returned_chars = sum(len(page_texts[number]) for number in selected)
    returned_tokens = sum(
        estimate_tokens(page_texts[number][:max_chars]) if include_text else 0
        for number in selected
    )
    document_tokens = estimate_tokens(full_text) if need_all_text else None
    token_report = {
        "pdfText": {
            "detailPages": len(page_infos),
            "scope": "whole-document" if need_all_text else "selected-pages",
            "characters": returned_chars,
            "estimatedTokensReturned": returned_tokens,
            "estimatedTokensAllPages": document_tokens if document_tokens is not None else returned_tokens,
        },
        "screenshots": image_estimates,
        "method": "text: 1/CJK char + 0.75/Latin word; images: 28px patch grid estimate",
    }

    failed_checks = [name for name, value in checks.items() if isinstance(value, dict) and value.get("ok") is False]
    return {
        "ok": not failed_checks,
        "path": str(path),
        "bytes": path.stat().st_size,
        "pageCount": total_pages,
        "detailPages": selected,
        "checkedPages": sorted(check_page_texts),
        "pageSizes": {f"{width}x{height}cm": numbers for (width, height), numbers in all_sizes.items()},
        "pages": page_infos,
        "checks": checks,
        "failedChecks": failed_checks,
        "tokenEstimate": token_report,
    }


def verify_pdf_command(request: dict) -> dict:
    """CLI handler used by ``word_engine.py verify``."""
    return verify_pdf(request)
