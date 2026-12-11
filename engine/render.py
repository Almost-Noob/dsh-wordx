"""PDF export and PNG page previews for Word Forge.

Two independent renderers are supported:

``word``
    Microsoft Word COM automation driven by
    :file:`engine/scripts/export_pdf.ps1`.  This is the preferred renderer:
    Word refreshes PAGE / NUMPAGES fields, headers, footers and tables of
    contents and computes the page count.  The source document is opened
    read-only and is never modified.

``libreoffice``
    ``soffice --headless --norestore --convert-to pdf`` used as a fallback
    when Word is not installed.  LibreOffice does not update Word fields, so
    the output may show stale field results.

Page PNGs are produced by :file:`engine/scripts/render_pdf.ps1`, which uses the
built-in ``Windows.Data.Pdf`` WinRT renderer (no external dependency, correct
CJK rendering).  It is also used to read page counts.

Public entry points
-------------------

``export_pdf_command(request)`` / ``preview_command(request)``
    JSON-in / JSON-out command handlers used by ``word_engine.py``.

``export_pdf(docx_path, pdf_path=None, timeout=240)``
    Export a document to PDF and return
    ``{ok, pdf, pageCount, engine[, wordPages][, warnings]}``.

``render_pdf_pages(pdf_path, out_dir, width=1240, pages=None)``
    Render 1-based pages of a PDF to ``page-NNN.png`` files and return
    ``{ok, pageCount, images: [{page, path, width, height, bytes}][, warnings]}``.

Failures raise :class:`common.EngineError` with a stable ``code`` such as
``FILE_NOT_FOUND``, ``NO_RENDERER``, ``BAD_PAGES``, ``RENDER_TIMEOUT`` or
``PDF_INVALID``; the CLI turns those into structured JSON.
"""

from __future__ import annotations

import base64
import json
import math
import os
import re
import shutil
import signal
import struct
import subprocess
import tempfile
import time
from datetime import datetime
from pathlib import Path
from typing import Any, Sequence

from common import EngineError, resolve_path

try:  # Windows-only; the module still imports on other platforms.
    import winreg
except ImportError:  # pragma: no cover - exercised only off Windows
    winreg = None  # type: ignore[assignment]


ENGINE_DIR = Path(__file__).resolve().parent
SCRIPTS_DIR = ENGINE_DIR / "scripts"
EXPORT_SCRIPT = SCRIPTS_DIR / "export_pdf.ps1"
RENDER_SCRIPT = SCRIPTS_DIR / "render_pdf.ps1"

SYSTEM_POWERSHELL = Path(r"C:\Windows\System32\WindowsPowerShell\v1.0\powershell.exe")
WORD_CANDIDATES: tuple[Path, ...] = (
    Path(r"C:\Program Files\Microsoft Office\root\Office16\WINWORD.EXE"),
    Path(r"C:\Program Files (x86)\Microsoft Office\root\Office16\WINWORD.EXE"),
    Path(r"C:\Program Files\Microsoft Office\Office16\WINWORD.EXE"),
    Path(r"C:\Program Files (x86)\Microsoft Office\Office16\WINWORD.EXE"),
    Path(r"C:\Program Files\Microsoft Office\root\Office15\WINWORD.EXE"),
    Path(r"C:\Program Files (x86)\Microsoft Office\root\Office15\WINWORD.EXE"),
)
SOFFICE_CANDIDATES: tuple[Path, ...] = (
    Path(r"C:\Program Files\LibreOffice\program\soffice.exe"),
    Path(r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"),
)

#: Default and allowed subprocess timeout (seconds).
DEFAULT_TIMEOUT_SECONDS = 240
MIN_TIMEOUT_SECONDS = 10
MAX_TIMEOUT_SECONDS = 600

#: PNG preview width limits (pixels).
DEFAULT_PREVIEW_WIDTH = 1240
MIN_PREVIEW_WIDTH = 200
MAX_PREVIEW_WIDTH = 3000

#: A rendered page smaller than this is treated as an empty/failed render.
MIN_PNG_BYTES = 1024
PDF_MAGIC = b"%PDF-"
PNG_MAGIC = b"\x89PNG\r\n\x1a\n"
PAGE_FILE_TEMPLATE = "page-{page:03d}.png"

_CREATE_NO_WINDOW = 0x08000000 if os.name == "nt" else 0
_UTF8_BOM = b"\xef\xbb\xbf"
#: Tolerance (seconds) when checking that a PNG was written by the render we
#: just started instead of being a stale file from an earlier run.
_FRESHNESS_TOLERANCE = 2.0


# ---------------------------------------------------------------------------
# Public API
# ---------------------------------------------------------------------------


def export_pdf(docx_path: str, pdf_path: str | None = None, timeout: int = 240) -> dict:
    """Export ``docx_path`` to PDF and return a structured result.

    ``pdf_path`` defaults to the document path with a ``.pdf`` suffix.  The
    source ``.docx`` is opened read-only and is never modified.  Errors raise
    :class:`EngineError`.
    """
    warnings: list[str] = []
    document = _resolve_existing_document(docx_path, None)
    seconds = _coerce_timeout(timeout, warnings)
    result = _export_document(document, pdf_path, None, seconds, warnings)
    return _attach_warnings(result, warnings)


def render_pdf_pages(
    pdf_path: str,
    out_dir: str,
    width: int = 1240,
    pages: list[int] | None = None,
) -> dict:
    """Render 1-based ``pages`` of ``pdf_path`` to PNGs inside ``out_dir``.

    ``pages=None`` renders every page.  The output directory is created when
    missing and existing ``page-NNN.png`` files are overwritten.
    """
    warnings: list[str] = []
    pdf = _resolve_existing_pdf(pdf_path, None)
    target_dir = _resolve_output_directory(out_dir, None, "PNG output directory")
    clean_width = _coerce_width(width, warnings)
    requested = _clean_page_request(pages, warnings)
    result = _render_pages(pdf, target_dir, clean_width, requested, DEFAULT_TIMEOUT_SECONDS, warnings)
    return _attach_warnings(result, warnings)


def export_pdf_command(request: dict) -> dict:
    """Handle the CLI ``export`` command (one JSON object in, one out)."""
    if not isinstance(request, dict):
        raise EngineError("the export request must be a JSON object", "BAD_REQUEST")
    warnings: list[str] = []
    base_dir = request.get("baseDir")
    document = _resolve_existing_document(request.get("path"), base_dir)
    timeout = _timeout_from_request(request, warnings, DEFAULT_TIMEOUT_SECONDS)
    pdf = _resolve_pdf_target(document, request.get("pdfPath"), base_dir, warnings)
    result = _export_document(document, pdf, None, timeout, warnings)
    return _attach_warnings(result, warnings)


def preview_command(request: dict) -> dict:
    """Handle the CLI ``preview`` command (export to PDF, then render PNGs)."""
    if not isinstance(request, dict):
        raise EngineError("the preview request must be a JSON object", "BAD_REQUEST")
    warnings: list[str] = []
    base_dir = request.get("baseDir")
    document = _resolve_existing_document(request.get("path"), base_dir)
    timeout = _timeout_from_request(request, warnings, DEFAULT_TIMEOUT_SECONDS)
    pdf = _resolve_pdf_target(document, request.get("pdfPath"), base_dir, warnings)
    width = _coerce_width(request.get("width"), warnings)
    pages = _clean_page_request(request.get("pages"), warnings)

    out_value = request.get("outDir")
    if out_value is None or (isinstance(out_value, str) and not out_value.strip()):
        out_dir = _new_preview_directory(document)
    else:
        out_dir = _resolve_output_directory(out_value, base_dir, "preview output directory")

    exported = _export_document(document, pdf, None, timeout, warnings)
    rendered = _render_pages(Path(exported["pdf"]), out_dir, width, pages, timeout, warnings)
    result = {
        "ok": True,
        "pdf": exported["pdf"],
        "pageCount": rendered["pageCount"],
        "engine": exported["engine"],
        "outDir": str(out_dir),
        "images": rendered["images"],
    }
    return _attach_warnings(result, warnings)


# ---------------------------------------------------------------------------
# Argument and path normalisation
# ---------------------------------------------------------------------------


def _resolve_existing_document(value: Any, base_dir: Any) -> Path:
    document = resolve_path(value, base_dir)
    if not document.is_file():
        raise EngineError(
            f"document not found: {document}",
            "FILE_NOT_FOUND",
            hint="check the path and make sure the .docx file still exists",
        )
    return document


def _resolve_existing_pdf(value: Any, base_dir: Any) -> Path:
    pdf = resolve_path(value, base_dir)
    if not pdf.is_file():
        raise EngineError(
            f"PDF not found: {pdf}",
            "FILE_NOT_FOUND",
            hint="export the document first or pass an existing PDF path",
        )
    _validate_pdf(pdf)
    return pdf


def _resolve_pdf_target(document: Path, value: Any, base_dir: Any, warnings: list[str]) -> Path:
    if value is None or (isinstance(value, str) and not value.strip()):
        return document.with_suffix(".pdf")
    pdf = resolve_path(value, base_dir)
    if _same_path(document, pdf):
        raise EngineError(
            "the PDF output path would overwrite the source document",
            "BAD_PATH",
            hint="choose a .pdf path that is different from the .docx file",
        )
    if pdf.exists() and pdf.is_dir():
        raise EngineError(f"the PDF output path is a directory: {pdf}", "BAD_PATH")
    if pdf.suffix.lower() != ".pdf":
        warnings.append(f"the PDF output path does not end with .pdf: {pdf}")
    return pdf


def _resolve_output_directory(value: Any, base_dir: Any, what: str) -> Path:
    directory = resolve_path(value, base_dir)
    if directory.exists() and not directory.is_dir():
        raise EngineError(f"the {what} is not a directory: {directory}", "BAD_PATH")
    try:
        directory.mkdir(parents=True, exist_ok=True)
    except OSError as error:
        raise EngineError(
            f"cannot create the {what} {directory}: {error}",
            "PERMISSION_DENIED",
            hint="pick a writable output directory",
        ) from error
    return directory


def _new_preview_directory(document: Path) -> Path:
    stamp = datetime.now().strftime("%Y%m%d-%H%M%S")
    base = document.parent / ".wordx-preview" / f"{document.stem}-{stamp}"
    candidate = base
    suffix = 1
    while candidate.exists():
        candidate = Path(f"{base}-{suffix}")
        suffix += 1
    return candidate


def _same_path(left: Any, right: Any) -> bool:
    return os.path.normcase(os.path.abspath(str(left))) == os.path.normcase(os.path.abspath(str(right)))


def _coerce_timeout(value: Any, warnings: list[str], default: float = DEFAULT_TIMEOUT_SECONDS) -> float:
    if value is None or (isinstance(value, str) and not value.strip()):
        seconds = float(default)
    else:
        try:
            seconds = float(value)
        except (TypeError, ValueError):
            raise EngineError(
                f"timeout must be a number of seconds, received {value!r}",
                "BAD_TIMEOUT",
            ) from None
        if math.isnan(seconds) or math.isinf(seconds) or seconds <= 0:
            raise EngineError(
                f"timeout must be a positive number of seconds, received {value!r}",
                "BAD_TIMEOUT",
            )
    if seconds < MIN_TIMEOUT_SECONDS:
        warnings.append(
            f"timeout {seconds:g}s is below the {MIN_TIMEOUT_SECONDS}s minimum; using {MIN_TIMEOUT_SECONDS}s"
        )
        seconds = float(MIN_TIMEOUT_SECONDS)
    elif seconds > MAX_TIMEOUT_SECONDS:
        warnings.append(
            f"timeout {seconds:g}s exceeds the {MAX_TIMEOUT_SECONDS}s maximum; using {MAX_TIMEOUT_SECONDS}s"
        )
        seconds = float(MAX_TIMEOUT_SECONDS)
    return seconds


def _timeout_from_request(request: dict, warnings: list[str], default: float) -> float:
    raw = request.get("timeoutMs")
    if raw is None or (isinstance(raw, str) and not raw.strip()):
        return _coerce_timeout(None, warnings, default)
    try:
        milliseconds = float(raw)
    except (TypeError, ValueError):
        raise EngineError(
            f"timeoutMs must be a number of milliseconds, received {raw!r}",
            "BAD_TIMEOUT",
        ) from None
    if math.isnan(milliseconds) or math.isinf(milliseconds) or milliseconds <= 0:
        raise EngineError(
            f"timeoutMs must be a positive number of milliseconds, received {raw!r}",
            "BAD_TIMEOUT",
        )
    return _coerce_timeout(milliseconds / 1000.0, warnings, default)


def _coerce_width(value: Any, warnings: list[str]) -> int:
    if value is None or (isinstance(value, str) and not value.strip()):
        width = DEFAULT_PREVIEW_WIDTH
    else:
        try:
            number = float(value)
        except (TypeError, ValueError):
            raise EngineError(
                f"width must be a number of pixels, received {value!r}",
                "BAD_WIDTH",
            ) from None
        if math.isnan(number) or math.isinf(number):
            raise EngineError(f"width must be a finite number, received {value!r}", "BAD_WIDTH")
        width = int(round(number))
    if width < MIN_PREVIEW_WIDTH:
        warnings.append(
            f"width {width}px is below the {MIN_PREVIEW_WIDTH}px minimum; using {MIN_PREVIEW_WIDTH}px"
        )
        width = MIN_PREVIEW_WIDTH
    elif width > MAX_PREVIEW_WIDTH:
        warnings.append(
            f"width {width}px exceeds the {MAX_PREVIEW_WIDTH}px maximum; using {MAX_PREVIEW_WIDTH}px"
        )
        width = MAX_PREVIEW_WIDTH
    return width


def _clean_page_request(value: Any, warnings: list[str]) -> list[int] | None:
    """Normalise a pages value to a list of unique positive ints (or ``None`` = all)."""
    if value is None:
        return None
    if isinstance(value, (int, float, str)) and not isinstance(value, bool):
        value = [value]
    if not isinstance(value, (list, tuple)):
        raise EngineError(
            "pages must be an array of 1-based page numbers",
            "BAD_PAGES",
            hint="pass pages such as [1, 3] or omit the field to render every page",
        )
    if len(value) == 0:
        return None
    selected: list[int] = []
    seen: set[int] = set()
    rejected: list[Any] = []
    for item in value:
        number = _coerce_page_number(item)
        if number is None or number < 1:
            rejected.append(item)
            continue
        if number in seen:
            continue
        seen.add(number)
        selected.append(number)
    for item in rejected:
        warnings.append(f"ignored invalid page number {item!r}; pages are 1-based positive integers")
    if not selected:
        raise EngineError(
            "no valid page numbers were requested",
            "BAD_PAGES",
            hint="pages are 1-based positive integers, for example [1, 2]",
        )
    return selected


def _coerce_page_number(value: Any) -> int | None:
    if isinstance(value, bool):
        return None
    if isinstance(value, int):
        return value
    if isinstance(value, float):
        return int(value) if math.isfinite(value) and value == int(value) else None
    if isinstance(value, str):
        text = value.strip()
        if re.fullmatch(r"[+-]?\d+", text):
            return int(text)
    return None


def _coerce_positive_int(value: Any) -> int:
    try:
        number = int(value)
    except (TypeError, ValueError):
        return 0
    return number if number > 0 else 0


def _attach_warnings(result: dict, warnings: list[str]) -> dict:
    if not warnings:
        return result
    merged = dict(result)
    merged["warnings"] = list(warnings)
    return merged


# ---------------------------------------------------------------------------
# Renderer discovery
# ---------------------------------------------------------------------------


def _system_powershell() -> str | None:
    if SYSTEM_POWERSHELL.is_file():
        return str(SYSTEM_POWERSHELL)
    return shutil.which("powershell.exe") or shutil.which("powershell")


def _find_word() -> str | None:
    for candidate in WORD_CANDIDATES:
        if candidate.is_file():
            return str(candidate)
    if winreg is not None:
        for hive in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
            key_path = r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\WINWORD.EXE"
            try:
                with winreg.OpenKey(hive, key_path) as key:
                    value = winreg.QueryValueEx(key, None)[0]
            except OSError:
                continue
            if value and Path(str(value)).is_file():
                return str(value)
    return None


def _find_soffice() -> str | None:
    for name in ("soffice.exe", "soffice"):
        found = shutil.which(name)
        if found:
            return found
    for candidate in SOFFICE_CANDIDATES:
        if candidate.is_file():
            return str(candidate)
    return None


def _detect_export_engines(warnings: list[str]) -> list[str]:
    """Return the export engines to try, in preference order."""
    powershell = _system_powershell()
    word = _find_word() if powershell is not None else None
    soffice = _find_soffice()

    engines: list[str] = []
    if word is not None:
        engines.append("word")
    if soffice is not None:
        engines.append("libreoffice")
    if not engines:
        raise EngineError(
            "no PDF renderer is available: neither Microsoft Word (COM automation) nor LibreOffice was found",
            "NO_RENDERER",
            hint="install Microsoft Office (Word) or LibreOffice, then retry",
        )
    if word is None and soffice is not None:
        if powershell is None:
            warnings.append(
                "Windows PowerShell was not found, so Word COM export is unavailable; using LibreOffice instead"
            )
        else:
            warnings.append(
                "Microsoft Word was not found; exporting the PDF with LibreOffice instead "
                "(Word field results may be stale)"
            )
    return engines


# ---------------------------------------------------------------------------
# PDF export
# ---------------------------------------------------------------------------


def _export_document(
    document: Path,
    pdf_value: Any,
    base_dir: Any,
    timeout: float,
    warnings: list[str],
) -> dict:
    pdf = _resolve_pdf_target(document, pdf_value, base_dir, warnings)
    _ensure_parent_directory(pdf)
    engines = _detect_export_engines(warnings)
    failures: list[tuple[str, EngineError]] = []

    for index, engine in enumerate(engines):
        try:
            if engine == "word":
                result = _export_with_word(document, pdf, timeout, warnings)
            else:
                result = _export_with_libreoffice(document, pdf, timeout, warnings)
        except EngineError as error:
            if error.code == "RENDER_TIMEOUT":
                raise
            failures.append((engine, error))
            remaining = engines[index + 1:]
            if remaining:
                warnings.append(
                    f"{engine} PDF export failed ({error.message}); falling back to {remaining[0]}"
                )
            continue

        _validate_pdf(pdf)
        page_count = _coerce_positive_int(result.get("pageCount"))
        if page_count <= 0:
            page_count = _pdf_page_count(pdf, timeout, warnings)
        if page_count <= 0:
            warnings.append("the exported PDF is valid but its page count could not be determined")
        result["ok"] = True
        result["pageCount"] = page_count
        result["pdf"] = str(pdf)
        result["engine"] = engine
        return result

    if failures and len(engines) == 1:
        raise failures[0][1]
    detail = " | ".join(f"{engine}: {error.message}" for engine, error in failures)
    raise EngineError(
        f"every PDF renderer failed: {detail}",
        "RENDER_FAILED",
        hint="close any application that has the document open and retry; installing LibreOffice as a fallback can help",
    )


def _export_with_word(document: Path, pdf: Path, timeout: float, warnings: list[str]) -> dict:
    before_ids = _word_process_ids()
    try:
        payload = _run_powershell_script(
            EXPORT_SCRIPT,
            {
                "DocxPath": str(document),
                "PdfPath": str(pdf),
                "TimeoutSeconds": int(math.ceil(timeout)),
            },
            timeout=timeout,
            what="Word PDF export",
        )
    finally:
        _cleanup_word_automation(before_ids, warnings)

    if payload.get("ok") is not True:
        message = str(payload.get("error") or "Microsoft Word could not export the document")
        error_type = payload.get("errorType")
        if error_type:
            message = f"{message} [{error_type}]"
        raise EngineError(
            f"Word PDF export failed: {message}",
            "RENDER_FAILED",
            hint="close any Word window that has the document open and retry; install LibreOffice to enable PDF export without Word",
        )

    leftover = payload.get("leftoverPids")
    if isinstance(leftover, list) and leftover:
        warnings.append(f"Word automation processes are still running after the export: {leftover}")

    page_count = _coerce_positive_int(payload.get("wordPages"))
    return {"engine": "word", "pageCount": page_count, "wordPages": page_count}


def _export_with_libreoffice(document: Path, pdf: Path, timeout: float, warnings: list[str]) -> dict:
    soffice = _find_soffice()
    if soffice is None:
        raise EngineError(
            "LibreOffice is not installed",
            "NO_RENDERER",
            hint="install LibreOffice or Microsoft Word to export PDFs",
        )
    temporary = Path(tempfile.mkdtemp(prefix="wordforge-pdf-"))
    try:
        command = [
            soffice,
            "--headless",
            "--norestore",
            "--convert-to",
            "pdf",
            "--outdir",
            str(temporary),
            str(document),
        ]
        returncode, stdout, stderr = _run_process(command, timeout, what="LibreOffice PDF conversion")
        produced = _wait_for_libreoffice_output(temporary, document, returncode, stdout, stderr, timeout)
        _ensure_parent_directory(pdf)
        try:
            if pdf.is_file():
                pdf.unlink()
            shutil.move(str(produced), str(pdf))
        except OSError as error:
            raise EngineError(
                f"cannot store the LibreOffice PDF at {pdf}: {error}",
                "PERMISSION_DENIED",
                hint="pick a writable PDF output path",
            ) from error
    finally:
        shutil.rmtree(temporary, ignore_errors=True)

    return {"engine": "libreoffice", "pageCount": 0}


def _wait_for_libreoffice_output(
    directory: Path,
    document: Path,
    returncode: int,
    stdout: str,
    stderr: str,
    timeout: float,
) -> Path:
    deadline = time.monotonic() + min(15.0, max(3.0, timeout / 4.0))
    produced: Path | None = None
    while True:
        try:
            candidates = [path for path in directory.glob("*.pdf") if path.is_file()]
        except OSError:
            candidates = []
        produced = _pick_converted_pdf(candidates, document)
        if produced is not None and produced.stat().st_size > 0:
            return produced
        if time.monotonic() >= deadline:
            break
        time.sleep(0.25)
    detail = (stderr or stdout or f"soffice exited with code {returncode}").strip()
    raise EngineError(
        f"LibreOffice did not produce a PDF: {detail[:600]}",
        "RENDER_FAILED",
        hint="make sure LibreOffice can open the document and that no LibreOffice instance is holding a lock on it",
    )


def _pick_converted_pdf(candidates: Sequence[Path], document: Path) -> Path | None:
    if not candidates:
        return None
    wanted = document.stem.lower()
    matching = [path for path in candidates if path.stem.lower() == wanted]
    pool = matching or list(candidates)
    try:
        pool.sort(key=lambda path: path.stat().st_mtime, reverse=True)
    except OSError:
        pass
    return pool[0]


def _ensure_parent_directory(pdf: Path) -> None:
    parent = pdf.parent
    try:
        parent.mkdir(parents=True, exist_ok=True)
    except OSError as error:
        raise EngineError(
            f"cannot create the PDF output directory {parent}: {error}",
            "PERMISSION_DENIED",
            hint="pick a writable PDF output path",
        ) from error


def _pdf_page_count(pdf: Path, timeout: float, warnings: list[str]) -> int:
    try:
        payload = _run_powershell_script(
            RENDER_SCRIPT,
            {"PdfPath": str(pdf), "InfoOnly": True},
            timeout=timeout,
            what="PDF page count",
        )
        if payload.get("ok") is True:
            count = _coerce_positive_int(payload.get("pageCount"))
            if count > 0:
                return count
            warnings.append("the Windows PDF engine reported an invalid page count")
        else:
            warnings.append(f"cannot read the PDF page count: {payload.get('error') or 'unknown error'}")
    except EngineError as error:
        warnings.append(f"cannot read the PDF page count with the Windows PDF engine ({error.message})")

    count = _count_pdf_pages_by_marker(pdf)
    if count > 0:
        warnings.append(f"page count read from the raw PDF content ({count} pages)")
    return count


# ---------------------------------------------------------------------------
# PDF validation
# ---------------------------------------------------------------------------


def _validate_pdf(pdf: Path) -> None:
    try:
        info = pdf.stat()
    except OSError:
        raise EngineError(
            f"the renderer produced no PDF file at {pdf}",
            "PDF_INVALID",
            hint="check that the export finished and the output directory is writable",
        ) from None
    if not pdf.is_file() or info.st_size < 8:
        raise EngineError(
            f"the renderer produced an empty or unreadable PDF: {pdf}",
            "PDF_INVALID",
            hint="retry the export; if it keeps failing check for a Word/LibreOffice error",
        )
    try:
        with pdf.open("rb") as handle:
            head = handle.read(1024)
    except OSError as error:
        raise EngineError(f"cannot read the exported PDF {pdf}: {error}", "PDF_INVALID") from error
    if head.startswith(_UTF8_BOM):
        head = head[len(_UTF8_BOM):]
    if not head.lstrip(b"\x00 \t\r\n").startswith(PDF_MAGIC):
        raise EngineError(
            f"the exported file is not a valid PDF (missing the %PDF- header): {pdf}",
            "PDF_INVALID",
            hint="retry the export; the renderer may have written an error page instead of a PDF",
        )


_PDF_PAGE_MARKER = re.compile(rb"/Type\s*/Page\b")


def _count_pdf_pages_by_marker(pdf: Path) -> int:
    """Best-effort page count from raw PDF bytes (used only as a fallback)."""
    try:
        data = pdf.read_bytes()
    except OSError:
        return 0
    return len(_PDF_PAGE_MARKER.findall(data))


# ---------------------------------------------------------------------------
# PNG rendering
# ---------------------------------------------------------------------------


def _render_pages(
    pdf: Path,
    out_dir: Path,
    width: int,
    requested: list[int] | None,
    timeout: float,
    warnings: list[str],
) -> dict:
    if os.name != "nt":
        raise EngineError(
            "PNG page rendering requires Windows (the built-in Windows.Data.Pdf renderer)",
            "NO_RENDERER",
            hint="run Word Forge on Windows 10/11 to render page previews",
        )
    _ensure_output_dir(out_dir)
    started_at = time.time()
    payload = _render_via_windows_pdf(pdf, out_dir, width, requested, timeout)

    page_count = _coerce_positive_int(payload.get("pageCount"))
    if page_count <= 0:
        raise EngineError(
            "the PDF renderer reported an invalid page count",
            "PDF_INVALID",
            hint="the PDF is probably damaged; export the document again",
        )
    rendered_numbers = _rendered_page_numbers(payload)

    if requested is None:
        expected = list(range(1, page_count + 1))
    else:
        expected = [page for page in requested if page <= page_count]
        dropped = [page for page in requested if page > page_count]
        for page in dropped:
            warnings.append(
                f"page {page} is outside the rendered document (1-{page_count}); it was ignored"
            )
        if not expected:
            raise EngineError(
                f"none of the requested pages exist in the PDF (valid range: 1-{page_count})",
                "BAD_PAGES",
                hint=f"use 1-based page numbers between 1 and {page_count}",
            )

    good, bad = _verify_page_files(out_dir, expected, started_at)
    retry_pages = sorted({page for page in expected if page not in rendered_numbers} | {page for page, _ in bad})
    if retry_pages:
        reasons = {page: reason for page, reason in bad}
        detail = ", ".join(f"page {page} ({reasons.get(page, 'not reported by the renderer')})" for page in retry_pages)
        warnings.append(f"retrying pages whose PNG output was missing or empty: {detail}")
        retry_started = time.time()
        try:
            retry_payload = _render_via_windows_pdf(pdf, out_dir, width, retry_pages, timeout)
        except EngineError as error:
            raise EngineError(
                f"PDF page rendering failed while retrying pages {retry_pages}: {error.message}",
                error.code,
                hint=error.hint,
            ) from error
        retry_count = _coerce_positive_int(retry_payload.get("pageCount"))
        if retry_count > 0:
            page_count = max(page_count, retry_count)
        retried_good, retried_bad = _verify_page_files(out_dir, retry_pages, retry_started)
        good.update(retried_good)
        if retried_bad:
            failures = ", ".join(f"page {page} ({reason})" for page, reason in retried_bad)
            raise EngineError(
                f"the PDF renderer could not produce PNG pages: {failures}",
                "RENDER_FAILED",
                hint="retry the preview; if the document has unusual page sizes try a different width",
            )

    images: list[dict[str, Any]] = []
    for page in expected:
        path = good[page]
        try:
            size_bytes = path.stat().st_size
        except OSError as error:
            raise EngineError(f"cannot read the rendered PNG {path}: {error}", "RENDER_FAILED") from error
        pixel_width, pixel_height = _png_dimensions(path)
        images.append(
            {
                "page": page,
                "path": str(path),
                "width": pixel_width,
                "height": pixel_height,
                "bytes": size_bytes,
            }
        )
    return {"ok": True, "pageCount": page_count, "images": images}


def _render_via_windows_pdf(
    pdf: Path,
    out_dir: Path,
    width: int,
    pages: list[int] | None,
    timeout: float,
) -> dict:
    arguments: dict[str, Any] = {
        "PdfPath": str(pdf),
        "OutDir": str(out_dir),
        "Width": int(width),
    }
    if pages is not None:
        arguments["Pages"] = ",".join(str(page) for page in pages)
    payload = _run_powershell_script(
        RENDER_SCRIPT,
        arguments,
        timeout=timeout,
        what="PDF page rendering",
    )
    if payload.get("ok") is not True:
        raise EngineError(
            f"PDF page rendering failed: {payload.get('error') or 'unknown error'}",
            "RENDER_FAILED",
            hint="make sure the PDF is complete and readable and retry the preview",
        )
    return payload


def _rendered_page_numbers(payload: dict) -> set[int]:
    raw = payload.get("pages")
    if isinstance(raw, dict):
        raw = [raw]
    if not isinstance(raw, list):
        return set()
    numbers: set[int] = set()
    for item in raw:
        if isinstance(item, dict):
            number = _coerce_positive_int(item.get("page"))
            if number > 0:
                numbers.add(number)
    return numbers


def _verify_page_files(
    out_dir: Path,
    pages: Sequence[int],
    started_at: float,
) -> tuple[dict[int, Path], list[tuple[int, str]]]:
    good: dict[int, Path] = {}
    bad: list[tuple[int, str]] = []
    for page in pages:
        path = out_dir / PAGE_FILE_TEMPLATE.format(page=page)
        try:
            info = path.stat()
        except OSError:
            bad.append((page, "no PNG file was written"))
            continue
        if info.st_size < MIN_PNG_BYTES:
            bad.append((page, f"the PNG is only {info.st_size} bytes"))
            continue
        try:
            with path.open("rb") as handle:
                signature = handle.read(8)
        except OSError as error:
            bad.append((page, f"the PNG is unreadable: {error}"))
            continue
        if signature != PNG_MAGIC:
            bad.append((page, "the output file is not a PNG image"))
            continue
        if info.st_mtime < started_at - _FRESHNESS_TOLERANCE:
            bad.append((page, "a stale file from an earlier render was left in place"))
            continue
        good[page] = path
    return good, bad


def _ensure_output_dir(out_dir: Path) -> None:
    try:
        out_dir.mkdir(parents=True, exist_ok=True)
    except OSError as error:
        raise EngineError(
            f"cannot create the PNG output directory {out_dir}: {error}",
            "PERMISSION_DENIED",
            hint="pick a writable preview directory",
        ) from error
    if not out_dir.is_dir():
        raise EngineError(f"the PNG output path is not a directory: {out_dir}", "BAD_PATH")


def _png_dimensions(path: Path) -> tuple[int, int]:
    try:
        from PIL import Image

        with Image.open(path) as image:
            return int(image.width), int(image.height)
    except Exception:  # noqa: BLE001 - fall back to parsing the PNG header
        pass
    try:
        header = path.read_bytes()[:24]
    except OSError as error:
        raise EngineError(f"cannot read the rendered PNG {path}: {error}", "RENDER_FAILED") from error
    if len(header) >= 24 and header.startswith(PNG_MAGIC):
        width, height = struct.unpack(">II", header[16:24])
        return int(width), int(height)
    raise EngineError(f"the rendered file is not a readable PNG: {path}", "RENDER_FAILED")


# ---------------------------------------------------------------------------
# Generic process helpers
# ---------------------------------------------------------------------------


def _run_powershell_script(
    script: Path,
    arguments: dict[str, Any],
    timeout: float,
    what: str,
) -> dict:
    powershell = _system_powershell()
    if powershell is None:
        raise EngineError(
            "Windows PowerShell is required for PDF rendering but was not found",
            "NO_RENDERER",
            hint="run Word Forge on Windows 10/11 where Windows PowerShell 5.1 is installed",
        )
    if not script.is_file():
        raise EngineError(
            f"the renderer script is missing: {script}",
            "RENDER_FAILED",
            hint="reinstall the Word Forge plugin; engine/scripts is incomplete",
        )
    command: list[str] = [
        powershell,
        "-NoProfile",
        "-NonInteractive",
        "-ExecutionPolicy",
        "Bypass",
        "-File",
        str(script),
    ]
    for key, value in arguments.items():
        if value is None:
            continue
        if isinstance(value, bool):
            if value:
                command.append(f"-{key}")
            continue
        command.append(f"-{key}")
        command.append(str(value))
    returncode, stdout, stderr = _run_process(command, timeout, what=what)
    return _parse_json_output(stdout, stderr, returncode, what=what)


def _run_process(command: Sequence[Any], timeout: float, what: str) -> tuple[int, str, str]:
    argv = [str(part) for part in command]
    try:
        process = subprocess.Popen(
            argv,
            stdin=subprocess.DEVNULL,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            cwd=str(ENGINE_DIR),
            creationflags=_CREATE_NO_WINDOW,
            close_fds=True,
        )
    except FileNotFoundError as error:
        raise EngineError(
            f"{what} could not start because {argv[0]!r} was not found: {error}",
            "NO_RENDERER",
            hint="install the missing renderer or repair the PATH",
        ) from error
    except OSError as error:
        raise EngineError(f"{what} could not start: {error}", "RENDER_FAILED") from error

    try:
        stdout, stderr = process.communicate(timeout=timeout)
    except subprocess.TimeoutExpired:
        _kill_process_tree(process)
        try:
            stdout, stderr = process.communicate(timeout=15)
        except subprocess.TimeoutExpired:
            stdout, stderr = b"", b""
        raise EngineError(
            f"{what} timed out after {int(timeout)} seconds and was terminated",
            "RENDER_TIMEOUT",
            hint="retry with a longer timeoutMs or close applications that may be holding the document",
        ) from None
    return process.returncode, _decode_bytes(stdout), _decode_bytes(stderr)


def _kill_process_tree(process: subprocess.Popen) -> None:
    if os.name == "nt":
        try:
            subprocess.run(
                ["taskkill", "/F", "/T", "/PID", str(process.pid)],
                stdin=subprocess.DEVNULL,
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                creationflags=_CREATE_NO_WINDOW,
                timeout=20,
                check=False,
            )
        except (OSError, subprocess.SubprocessError):
            pass
    else:  # pragma: no cover - Windows is the supported platform
        try:
            os.killpg(os.getpgid(process.pid), signal.SIGKILL)
        except (OSError, ProcessLookupError):
            pass
    try:
        process.kill()
    except OSError:
        pass


def _decode_bytes(raw: bytes | None) -> str:
    if not raw:
        return ""
    if raw.startswith(b"\xff\xfe") or raw.startswith(b"\xfe\xff"):
        try:
            return raw.decode("utf-16")
        except UnicodeDecodeError:
            pass
    try:
        return raw.decode("utf-8-sig")
    except UnicodeDecodeError:
        pass
    for encoding in ("mbcs", "gbk", "cp1252"):
        try:
            return raw.decode(encoding)
        except (UnicodeDecodeError, LookupError):
            continue
    return raw.decode("utf-8", errors="replace")


def _parse_json_output(stdout: str, stderr: str, returncode: int, what: str) -> dict:
    text = (stdout or "").strip()
    candidates: list[str] = []
    if text:
        candidates.append(text)
        for line in reversed(text.splitlines()):
            stripped = line.strip()
            if stripped.startswith("{") and stripped.endswith("}"):
                candidates.append(stripped)
        start, end = text.find("{"), text.rfind("}")
        if 0 <= start < end:
            candidates.append(text[start : end + 1])
    for candidate in candidates:
        try:
            value = json.loads(candidate)
        except (json.JSONDecodeError, ValueError):
            continue
        if isinstance(value, dict):
            return value

    details: list[str] = []
    stderr_text = (stderr or "").strip()
    stdout_text = (stdout or "").strip()
    if stderr_text:
        details.append(stderr_text[-800:])
    if stdout_text:
        details.append(stdout_text[-800:])
    if not details:
        details.append(f"it exited with code {returncode} and printed nothing")
    raise EngineError(
        f"{what} failed: " + " | ".join(details),
        "RENDER_FAILED",
        hint="the PowerShell renderer did not return a JSON result; check that Microsoft Word and PowerShell are working",
    )


# ---------------------------------------------------------------------------
# Defensive Word automation cleanup (Python side)
# ---------------------------------------------------------------------------

_WINWORD_QUERY = "Get-Process -Name WINWORD -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id | ConvertTo-Json -Compress"
_WINWORD_DETAIL_QUERY = (
    "$ErrorActionPreference='SilentlyContinue';"
    "Get-CimInstance -ClassName Win32_Process -Filter 'Name=\"WINWORD.EXE\"' |"
    " Select-Object @{Name='id';Expression={[int]$_.ProcessId}},"
    "@{Name='commandLine';Expression={[string]$_.CommandLine}} |"
    " ConvertTo-Json -Compress"
)


def _word_process_ids() -> list[int] | None:
    """Return live WINWORD PIDs, or ``None`` when the query itself failed."""
    text = _run_encoded_powershell(_WINWORD_QUERY)
    if text is None:
        return None
    stripped = text.strip()
    if not stripped:
        return []
    try:
        value = json.loads(stripped)
    except (json.JSONDecodeError, ValueError):
        return None
    if isinstance(value, int):
        return [value]
    if isinstance(value, list):
        ids: list[int] = []
        for item in value:
            if isinstance(item, int):
                ids.append(item)
            elif isinstance(item, str) and item.strip().isdigit():
                ids.append(int(item))
        return ids
    return None


def _word_process_details() -> dict[int, str] | None:
    text = _run_encoded_powershell(_WINWORD_DETAIL_QUERY)
    if text is None:
        return None
    stripped = text.strip()
    if not stripped:
        return {}
    try:
        value = json.loads(stripped)
    except (json.JSONDecodeError, ValueError):
        return None
    if isinstance(value, dict):
        value = [value]
    if not isinstance(value, list):
        return None
    details: dict[int, str] = {}
    for item in value:
        if not isinstance(item, dict):
            continue
        raw_id = item.get("id")
        try:
            process_id = int(raw_id)
        except (TypeError, ValueError):
            continue
        details[process_id] = str(item.get("commandLine") or "")
    return details


def _cleanup_word_automation(before_ids: list[int] | None, warnings: list[str]) -> None:
    """Kill Word automation instances left behind by this export, never a user's Word.

    Safety rules: only runs when there was no WINWORD process before the export,
    only inspects processes that appeared after it started, waits up to three
    seconds for a graceful exit and only force-kills a process whose command
    line still contains ``/Automation``.  Any failure is reported as a warning.
    """
    if os.name != "nt" or before_ids is None:
        if os.name == "nt" and before_ids is None:
            warnings.append(
                "could not check for pre-existing Word processes; defensive Word automation cleanup was skipped"
            )
        return
    if len(before_ids) > 0:
        return
    try:
        after_ids = _word_process_ids()
        if not after_ids:
            return
        new_ids = [process_id for process_id in after_ids if process_id not in before_ids]
        if not new_ids:
            return
        for pause in (0.5, 1.0, 1.5):
            time.sleep(pause)
            alive = _word_process_ids()
            if alive is None:
                warnings.append(
                    f"could not verify whether Word automation processes are still running: {new_ids}"
                )
                return
            new_ids = [process_id for process_id in new_ids if process_id in alive]
            if not new_ids:
                return
        details = _word_process_details()
        if details is None:
            warnings.append(
                "Word automation processes may still be running "
                f"(PIDs: {new_ids}); they were not killed because their command lines could not be inspected"
            )
            return
        for process_id in new_ids:
            command_line = details.get(process_id, "")
            if "/automation" not in command_line.lower():
                warnings.append(
                    f"a Word process (PID {process_id}) appeared during the export but is not an automation "
                    "instance; it was left running"
                )
                continue
            _taskkill(process_id)
            alive = _word_process_ids()
            if alive is not None and process_id in alive:
                warnings.append(f"could not stop the left-over Word automation process (PID {process_id})")
    except Exception as error:  # noqa: BLE001 - cleanup must never break the export
        warnings.append(f"Word automation cleanup failed: {error}")


def _taskkill(process_id: int) -> None:
    try:
        subprocess.run(
            ["taskkill", "/F", "/T", "/PID", str(process_id)],
            stdin=subprocess.DEVNULL,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            creationflags=_CREATE_NO_WINDOW,
            timeout=20,
            check=False,
        )
    except (OSError, subprocess.SubprocessError):
        pass


def _run_encoded_powershell(script: str, timeout: float = 20.0) -> str | None:
    """Run a small PowerShell snippet and return stdout (``None`` on failure)."""
    powershell = _system_powershell()
    if powershell is None:
        return None
    try:
        encoded = base64.b64encode(script.encode("utf-16-le")).decode("ascii")
    except (UnicodeEncodeError, LookupError):
        return None
    command = [
        powershell,
        "-NoProfile",
        "-NonInteractive",
        "-ExecutionPolicy",
        "Bypass",
        "-EncodedCommand",
        encoded,
    ]
    try:
        _, stdout, _ = _run_process(command, timeout, what="PowerShell query")
    except EngineError:
        return None
    return stdout
