"""Word Forge editing engine.

Applies an ordered array of targeted operations to an existing .docx while
preserving everything the operations do not touch.  Paragraph indices are the
same body-paragraph ordinals that :mod:`read` reports, so the model can read a
document, edit it by index, and read it again.
"""

from __future__ import annotations

import os
import re
import tempfile
from pathlib import Path
from typing import Any, Iterable

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph

from common import (
    EngineError,
    add_rich_text,
    apply_paragraph_format,
    apply_run_format,
    apply_style_spec,
    body_paragraph_elements,
    body_table_elements,
    clear_paragraph,
    element_text,
    ensure_style,
    iter_body_blocks,
    resolve_path,
    set_document_properties,
    set_table_alignment,
    set_table_borders,
    set_table_cell_margins,
)

from create import (
    _write_header_footer,
    apply_page_spec,
    insert_blocks,
    infer_theme,
    Builder,
)


def _as_paragraph(element, document) -> Paragraph:
    return Paragraph(element, document._body)


def _body_paragraphs(document) -> list[Paragraph]:
    return [Paragraph(element, document._body) for element in body_paragraph_elements(document)]


def _body_tables(document) -> list[Table]:
    return [Table(element, document._body) for element in body_table_elements(document)]


def _iter_paragraphs_everywhere(document) -> Iterable[Paragraph]:
    """Yield body, table-cell, header and footer paragraphs for replace operations."""
    for paragraph in _body_paragraphs(document):
        yield paragraph
    for table in _body_tables(document):
        yield from _table_cell_paragraphs(table)
    for section in document.sections:
        for container in (
            section.header, section.footer,
            section.first_page_header, section.first_page_footer,
            section.even_page_header, section.even_page_footer,
        ):
            try:
                if container.is_linked_to_previous:
                    continue
                for paragraph in container.paragraphs:
                    yield paragraph
            except Exception:
                continue


def _table_cell_paragraphs(table: Table) -> Iterable[Paragraph]:
    seen = set()
    for row in table.rows:
        for cell in row.cells:
            if id(cell._tc) in seen:
                continue
            seen.add(id(cell._tc))
            for paragraph in cell.paragraphs:
                yield paragraph
            for nested in cell.tables:
                yield from _table_cell_paragraphs(nested)


def _paragraph_has_field(paragraph: Paragraph) -> bool:
    return paragraph._p.find(".//" + qn("w:instrText")) is not None


def _replace_in_paragraph(paragraph: Paragraph, pattern: re.Pattern, replacement: str,
                          replace_all: bool) -> int:
    """Replace matches while keeping the formatting of the matched runs."""
    if _paragraph_has_field(paragraph):
        return 0
    runs = paragraph.runs
    texts = [run.text for run in runs]
    full = "".join(texts)
    if not full:
        return 0
    matches = list(pattern.finditer(full))
    if not matches:
        return 0
    if not replace_all:
        matches = matches[:1]
    # Apply from the end so earlier offsets stay valid.
    for match in reversed(matches):
        start, end = match.span()
        if start == end:
            continue
        new_text = pattern.sub(replacement, match.group(0), count=1)
        _replace_span(runs, start, end, new_text)
    return len(matches)


def _replace_span(runs, start: int, end: int, replacement: str) -> None:
    offset = 0
    first = None
    last = None
    for index, run in enumerate(runs):
        text = run.text
        run_start = offset
        run_end = offset + len(text)
        if first is None and run_end >= start and run_start <= end:
            first = (index, run_start)
        if first is not None and run_start < end:
            last = (index, run_start)
        offset = run_end
    if first is None or last is None:
        return
    first_index, first_start = first
    last_index, last_start = last
    first_run = runs[first_index]
    prefix = first_run.text[: max(0, start - first_start)]
    if first_index == last_index:
        first_run.text = prefix + replacement + first_run.text[max(0, end - first_start):]
        return
    first_run.text = prefix + replacement
    for index in range(first_index + 1, last_index):
        runs[index].text = ""
    last_run = runs[last_index]
    suffix_start = max(0, end - last_start)
    last_run.text = last_run.text[suffix_start:] if suffix_start < len(last_run.text) else ""


def _find_paragraph(paragraphs: list[Paragraph], needle: str, occurrence: int = 1,
                    ignore_case: bool = False) -> Paragraph | None:
    matches = 0
    for paragraph in paragraphs:
        text = element_text(paragraph._p)
        if ignore_case:
            found = needle.lower() in text.lower()
        else:
            found = needle in text
        if found:
            matches += 1
            if matches == occurrence:
                return paragraph
    return None


def _clear_cell(cell) -> Paragraph:
    cell.text = ""
    return cell.paragraphs[0]


class Editor:
    """Applies one edit request to a document."""

    def __init__(self, document, *, base_dir: str | Path | None = None,
                 document_dir: str | Path | None = None):
        self.document = document
        self.base_dir = base_dir
        self.document_dir = document_dir
        self.warnings: list[str] = []
        self.applied: list[dict[str, Any]] = []
        self.theme = infer_theme(document)

    # -- helpers ---------------------------------------------------------
    def paragraphs(self) -> list[Paragraph]:
        return _body_paragraphs(self.document)

    def tables(self) -> list[Table]:
        return _body_tables(self.document)

    def resolve_paragraph(self, target: Any) -> Paragraph:
        paragraphs = self.paragraphs()
        if isinstance(target, int) and not isinstance(target, bool):
            target = {"paragraph": target}
        if not isinstance(target, dict):
            raise EngineError("target must be an object or paragraph index", "BAD_TARGET")
        if "paragraph" in target or "index" in target:
            index = int(target.get("paragraph", target.get("index")))
            if index < 0 or index >= len(paragraphs):
                raise EngineError(
                    f"paragraph index {index} is out of range (document has {len(paragraphs)} body paragraphs)",
                    "TARGET_NOT_FOUND",
                )
            return paragraphs[index]
        needle = target.get("find", target.get("text", target.get("contains")))
        if needle is not None:
            occurrence = int(target.get("occurrence", 1))
            paragraph = _find_paragraph(paragraphs, str(needle), occurrence, bool(target.get("ignoreCase")))
            if paragraph is None:
                raise EngineError(f"no paragraph contains {needle!r} (occurrence {occurrence})", "TARGET_NOT_FOUND")
            return paragraph
        raise EngineError("target requires paragraph/index/find", "BAD_TARGET")

    def resolve_table(self, target: Any) -> Table:
        tables = self.tables()
        index = target
        if isinstance(target, dict):
            index = target.get("table", target.get("index"))
        try:
            index = int(index)
        except (TypeError, ValueError):
            raise EngineError("table target requires a table index", "BAD_TARGET")
        if index < 0 or index >= len(tables):
            raise EngineError(f"table index {index} is out of range (document has {len(tables)} tables)", "TARGET_NOT_FOUND")
        return tables[index]

    def _record(self, op_name: str, **details) -> None:
        self.applied.append({"op": op_name, **details})

    # -- operations ------------------------------------------------------
    def apply(self, operations: list[dict]) -> None:
        if not isinstance(operations, list) or not operations:
            raise EngineError("operations must be a non-empty array", "BAD_OPERATIONS")
        for index, operation in enumerate(operations):
            if not isinstance(operation, dict):
                raise EngineError(f"operation {index} must be an object", "BAD_OPERATIONS")
            name = operation.get("op") or operation.get("type")
            if not isinstance(name, str):
                raise EngineError(f"operation {index} is missing op", "BAD_OPERATIONS")
            handler = getattr(self, f"op_{name}", None)
            if handler is None:
                raise EngineError(f"unknown edit operation {name!r}", "BAD_OP")
            handler(operation)

    def op_set_text(self, operation: dict) -> None:
        paragraph = self.resolve_paragraph(operation.get("target"))
        preserve = bool(operation.get("preserveFormat", True))
        captured = None
        if preserve and paragraph._p.findall(qn("w:r")):
            for run_element in paragraph._p.findall(qn("w:r")):
                rPr = run_element.find(qn("w:rPr"))
                if rPr is not None:
                    captured = rPr
                    break
        style = operation.get("style")
        text = operation.get("runs", operation.get("text", ""))
        clear_paragraph(paragraph)
        if style:
            try:
                paragraph.style = str(style)
            except KeyError:
                self.warnings.append(f"style {style!r} does not exist")
        add_rich_text(paragraph, text, operation.get("format") or operation.get("runFormat"))
        if captured is not None and isinstance(text, str):
            for run in paragraph.runs:
                if run._element.find(qn("w:rPr")) is None:
                    run._element.insert(0, _copy_element(captured))
        self._record("set_text", paragraph=_paragraph_index(self.paragraphs(), paragraph))

    def op_replace(self, operation: dict) -> None:
        find = operation.get("find")
        if not isinstance(find, str) or find == "":
            raise EngineError("replace requires a non-empty find string", "BAD_OP")
        replacement = str(operation.get("replace", ""))
        flags = 0 if operation.get("caseSensitive") else re.IGNORECASE
        try:
            pattern = re.compile(find if operation.get("regex") else re.escape(find), flags)
        except re.error as error:
            raise EngineError(f"invalid regular expression: {error}", "BAD_REGEX")
        replace_all = bool(operation.get("all", True))
        scope = str(operation.get("scope", "all")).lower()
        if scope == "body":
            paragraphs = self.paragraphs()
        else:
            paragraphs = list(_iter_paragraphs_everywhere(self.document))
        total = 0
        for paragraph in paragraphs:
            total += _replace_in_paragraph(paragraph, pattern, replacement, replace_all)
            if total and not replace_all:
                break
        if total == 0:
            self.warnings.append(f"replace found no match for {find!r}")
        self._record("replace", find=find, replaced=total)

    def op_set_paragraph_format(self, operation: dict) -> None:
        paragraph = self.resolve_paragraph(operation.get("target"))
        fmt = operation.get("format") or operation.get("paragraphFormat") or {}
        if not isinstance(fmt, dict):
            raise EngineError("format must be an object", "BAD_OP")
        apply_paragraph_format(paragraph, fmt)
        if operation.get("style"):
            try:
                paragraph.style = str(operation["style"])
            except KeyError:
                self.warnings.append(f"style {operation['style']!r} does not exist")
        self._record("set_paragraph_format", paragraph=_paragraph_index(self.paragraphs(), paragraph))

    def op_set_run_format(self, operation: dict) -> None:
        paragraph = self.resolve_paragraph(operation.get("target"))
        fmt = operation.get("format") or operation.get("runFormat") or {}
        if not isinstance(fmt, dict):
            raise EngineError("format must be an object", "BAD_OP")
        selection = operation.get("run", operation.get("runs", "all"))
        runs = list(paragraph.runs)
        if selection == "all" or selection is None:
            targets = runs
        elif isinstance(selection, int) and not isinstance(selection, bool):
            if selection < 0 or selection >= len(runs):
                raise EngineError(f"run index {selection} is out of range ({len(runs)} runs)", "TARGET_NOT_FOUND")
            targets = [runs[selection]]
        elif isinstance(selection, list):
            targets = []
            for item in selection:
                index = int(item)
                if index < 0 or index >= len(runs):
                    raise EngineError(f"run index {index} is out of range ({len(runs)} runs)", "TARGET_NOT_FOUND")
                targets.append(runs[index])
        else:
            raise EngineError("run must be 'all', an index, or an array of indices", "BAD_OP")
        for run in targets:
            apply_run_format(run, fmt)
        self._record("set_run_format", paragraph=_paragraph_index(self.paragraphs(), paragraph), runs=len(targets))

    def op_set_paragraph_style(self, operation: dict) -> None:
        paragraph = self.resolve_paragraph(operation.get("target"))
        style = operation.get("style")
        if not style:
            raise EngineError("set_paragraph_style requires style", "BAD_OP")
        try:
            paragraph.style = str(style)
        except KeyError:
            raise EngineError(f"style {style!r} does not exist", "STYLE_NOT_FOUND")
        self._record("set_paragraph_style", paragraph=_paragraph_index(self.paragraphs(), paragraph), style=style)

    def op_insert_blocks(self, operation: dict) -> None:
        blocks = operation.get("blocks")
        if not isinstance(blocks, list) or not blocks:
            raise EngineError("insert_blocks requires a non-empty blocks array", "BAD_OP")
        target = operation.get("target")
        anchor = None
        before = str(operation.get("position", "after")).lower() in ("before", "above")
        if isinstance(target, dict):
            position = target.get("position")
            if position:
                before = str(position).lower() in ("before", "above")
            if "table" in target and "paragraph" not in target:
                anchor = self.resolve_table(target)._tbl
            elif target.get("position") in ("start", "beginning"):
                body = list(self.document.element.body.iterchildren())
                anchor = body[0] if body else None
                before = True
            elif target.get("position") in ("end", "append"):
                anchor = None
            else:
                anchor = self.resolve_paragraph(target)._p
        elif isinstance(target, int) and not isinstance(target, bool):
            anchor = self.resolve_paragraph(target)._p
        elif target is None and str(operation.get("position", "")).lower() in ("start", "beginning"):
            body = list(self.document.element.body.iterchildren())
            anchor = body[0] if body else None
            before = True
        counts = insert_blocks(
            self.document, blocks, anchor=anchor, before=before,
            base_dir=self.base_dir, document_dir=self.document_dir,
            theme=self.theme, warnings=self.warnings,
        )
        self._record("insert_blocks", blocks=len(blocks), counts=counts)

    def op_append_blocks(self, operation: dict) -> None:
        self.op_insert_blocks({"blocks": operation.get("blocks"), "target": None, "position": "end"})

    def op_delete(self, operation: dict) -> None:
        if "from" in operation and "to" in operation:
            body = list(self.document.element.body.iterchildren())
            start = int(operation["from"])
            end = int(operation.get("to", start))
            paragraphs = self.paragraphs()
            if start < 0 or end >= len(paragraphs) or start > end:
                raise EngineError("delete range is out of bounds", "TARGET_NOT_FOUND")
            first_element = paragraphs[start]._p
            last_element = paragraphs[end]._p
            started = False
            removed = 0
            for child in body:
                if child is first_element:
                    started = True
                if started:
                    if child.tag in (qn("w:p"), qn("w:tbl")):
                        child.getparent().remove(child)
                        removed += 1
                if child is last_element:
                    break
            self._record("delete", paragraphs=removed)
            return
        target = operation.get("target")
        if isinstance(target, dict) and ("table" in target) and ("paragraph" not in target):
            table = self.resolve_table(target)
            table._tbl.getparent().remove(table._tbl)
            self._record("delete", tables=1)
            return
        paragraph = self.resolve_paragraph(target)
        paragraph._p.getparent().remove(paragraph._p)
        self._record("delete", paragraphs=1)

    def op_set_style(self, operation: dict) -> None:
        name = operation.get("name")
        if not name:
            raise EngineError("set_style requires a style name", "BAD_OP")
        style_type = WD_STYLE_TYPE.PARAGRAPH
        if str(operation.get("type", "paragraph")).lower() in ("character", "char"):
            style_type = WD_STYLE_TYPE.CHARACTER
        elif str(operation.get("type", "")).lower() == "table":
            style_type = WD_STYLE_TYPE.TABLE
        style = ensure_style(self.document, str(name), style_type=style_type)
        apply_style_spec(self.document, style, operation)
        self._record("set_style", style=name)

    op_add_style = op_set_style

    def op_set_page(self, operation: dict) -> None:
        sections = self.document.sections
        index = int(operation.get("section", 0))
        if index < 0 or index >= len(sections):
            raise EngineError(f"section index {index} is out of range", "TARGET_NOT_FOUND")
        page = operation.get("page") or operation.get("format") or {}
        apply_page_spec(self.document, sections[index], page)
        self._record("set_page", section=index)

    def op_set_header(self, operation: dict) -> None:
        self._set_header_footer(operation, "header")

    def op_set_footer(self, operation: dict) -> None:
        self._set_header_footer(operation, "footer")

    def _set_header_footer(self, operation: dict, kind: str) -> None:
        sections = self.document.sections
        index = int(operation.get("section", 0))
        if index < 0 or index >= len(sections):
            raise EngineError(f"section index {index} is out of range", "TARGET_NOT_FOUND")
        section = sections[index]
        spec = operation.get(kind) or operation.get("content") or operation.get("text")
        if isinstance(spec, str):
            spec = {"text": spec}
        if not isinstance(spec, dict):
            raise EngineError(f"{kind} requires an object or string", "BAD_OP")
        container = section.header if kind == "header" else section.footer
        _write_header_footer(container, spec, paragraph_style="Header" if kind == "header" else "Footer")
        self._record(kind, section=index)

    def op_set_cell(self, operation: dict) -> None:
        table = self.resolve_table(operation.get("target", {"table": operation.get("table")}))
        row = int(operation.get("row", 0))
        column = int(operation.get("col", operation.get("column", 0)))
        if row < 0 or row >= len(table.rows) or column < 0 or column >= len(table.columns):
            raise EngineError(f"cell ({row},{column}) is out of range", "TARGET_NOT_FOUND")
        cell_spec = operation.get("cell") or operation
        if not isinstance(cell_spec, dict):
            raise EngineError("cell must be an object", "BAD_OP")
        builder = Builder(self.document, self.theme)
        is_header = bool(operation.get("header", False))
        builder._write_table_cell(
            table.cell(row, column), cell_spec,
            is_header=is_header, row_index=row, column_index=column,
            columns_total=len(table.columns), table_cfg=self.theme.get("table") or {},
        )
        if operation.get("merge") is True:
            target = operation.get("to")
            if isinstance(target, dict):
                end_row = int(target.get("row", row))
                end_col = int(target.get("col", target.get("column", column)))
                card = table.cell(row, column).merge(table.cell(end_row, end_col))
                self._record("merge_cells", rows=(row, end_row), columns=(column, end_col))
        self._record("set_cell", table=operation.get("table"), row=row, column=column)

    def op_merge_cells(self, operation: dict) -> None:
        table = self.resolve_table(operation.get("target", {"table": operation.get("table")}))
        start = operation.get("from") or {}
        end = operation.get("to") or {}
        row = int(start.get("row", 0)); column = int(start.get("col", start.get("column", 0)))
        end_row = int(end.get("row", row)); end_column = int(end.get("col", end.get("column", column)))
        if row > end_row or column > end_column:
            raise EngineError("merge_cells from must precede to", "BAD_OP")
        if end_row >= len(table.rows) or end_column >= len(table.columns):
            raise EngineError("merge range is out of bounds", "TARGET_NOT_FOUND")
        table.cell(row, column).merge(table.cell(end_row, end_column))
        self._record("merge_cells", rows=(row, end_row), columns=(column, end_column))

    def op_set_table_format(self, operation: dict) -> None:
        table = self.resolve_table(operation.get("target", {"table": operation.get("table")}))
        if operation.get("borders") is not None:
            set_table_borders(table, operation["borders"])
        if operation.get("cellPadding"):
            set_table_cell_margins(table, operation["cellPadding"])
        if operation.get("align"):
            set_table_alignment(table, operation["align"])
        if operation.get("style"):
            try:
                table.style = str(operation["style"])
            except KeyError:
                self.warnings.append(f"table style {operation['style']!r} does not exist")
        self._record("set_table_format")

    def op_set_properties(self, operation: dict) -> None:
        properties = operation.get("properties") or operation.get("value") or {}
        if not isinstance(properties, dict):
            raise EngineError("properties must be an object", "BAD_OP")
        set_document_properties(self.document, properties)
        self._record("set_properties", keys=list(properties))

    def op_update_fields(self, operation: dict) -> None:
        # Fields are refreshed by Word on open (updateFields) and by the preview exporter.
        self._record("update_fields")


def _copy_element(element):
    import copy

    return copy.deepcopy(element)


def _paragraph_index(paragraphs: list[Paragraph], paragraph: Paragraph) -> int:
    for index, candidate in enumerate(paragraphs):
        if candidate._p is paragraph._p:
            return index
    return -1


def edit_document(request: dict) -> dict:
    base_dir = request.get("baseDir")
    path = resolve_path(request.get("path"), base_dir)
    if not path.is_file():
        raise EngineError(f"document not found: {path}", "FILE_NOT_FOUND")
    if path.suffix.lower() != ".docx":
        raise EngineError("only .docx documents can be edited; convert .doc first", "NOT_DOCX")
    output_path = request.get("outputPath")
    destination = resolve_path(output_path, base_dir) if output_path else path
    dry_run = bool(request.get("dryRun", False))

    document = Document(str(path))
    editor = Editor(document, base_dir=base_dir, document_dir=destination.parent)
    editor.apply(request.get("operations") or [])

    if not dry_run:
        destination.parent.mkdir(parents=True, exist_ok=True)
        if destination.resolve() == path.resolve():
            handle, temp_name = tempfile.mkstemp(prefix=".wordx-", suffix=".docx", dir=str(path.parent))
            os.close(handle)
            try:
                document.save(temp_name)
                os.replace(temp_name, str(destination))
            finally:
                if os.path.exists(temp_name):
                    try:
                        os.remove(temp_name)
                    except OSError:
                        pass
        else:
            document.save(str(destination))

    saved = document if dry_run else Document(str(destination))
    blocks = list(iter_body_blocks(saved))
    stats = {
        "paragraphs": sum(1 for kind, _ in blocks if kind == "paragraph"),
        "tables": sum(1 for kind, _ in blocks if kind == "table"),
        "formulas": len(saved.element.body.findall(".//" + qn("m:oMath"))),
    }
    return {
        "ok": True,
        "path": str(path),
        "savedTo": str(destination),
        "inPlace": destination.resolve() == path.resolve(),
        "dryRun": dry_run,
        "applied": editor.applied,
        "warnings": editor.warnings,
        "stats": stats,
    }
