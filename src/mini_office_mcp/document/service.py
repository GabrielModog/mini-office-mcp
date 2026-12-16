"""Word document operations. Small, composable functions that take a .docx path and return JSON-friendly data.

Conventions:
- Paragraph and table indexes are 0-based, in document order (``list_paragraphs`` / ``list_tables``).
  Paragraph indexes count body paragraphs only (not the text inside tables).
- Table rows and columns are 0-based too.
- Write operations save the file in place, or to ``output_path`` when given.
- Legacy ``.doc`` files are not supported: save them as ``.docx`` first.
"""

from __future__ import annotations

import contextlib
import re
from typing import Any, Literal

from docx.document import Document
from docx.text.paragraph import Paragraph

from mini_office_mcp.core import paths
from mini_office_mcp.core.errors import InvalidReferenceError, NotFoundError
from mini_office_mcp.core.values import MatchMode
from mini_office_mcp.document import docx_backend as backend


def _style_name(paragraph: Paragraph) -> str | None:
    try:
        return paragraph.style.name if paragraph.style is not None else None
    except (KeyError, AttributeError):
        return None


def _para_dict(index: int, paragraph: Paragraph) -> dict[str, Any]:
    return {"index": index, "style": _style_name(paragraph), "text": paragraph.text}


def _text_matches(text: str, query: str, mode: MatchMode, case_sensitive: bool) -> bool:
    if mode == "regex":
        return re.search(query, text, 0 if case_sensitive else re.IGNORECASE) is not None
    if not case_sensitive:
        text, query = text.casefold(), query.casefold()
    if mode == "exact":
        return text.strip() == query.strip()
    if mode == "contains":
        return query in text
    raise ValueError(f"Unknown match mode: {mode!r} (use 'exact', 'contains' or 'regex')")


def _all_paragraphs(document: Document) -> list[Paragraph]:
    """Body paragraphs plus paragraphs inside table cells (used for search/replace)."""
    found = list(document.paragraphs)
    for table in document.tables:
        for row in table.rows:
            for cell in row.cells:
                found.extend(cell.paragraphs)
    return found


def _apply_style(document: Document, paragraph: Paragraph, style: str | None) -> None:
    if style:
        try:
            paragraph.style = document.styles[style]
        except KeyError as exc:
            raise NotFoundError(f"Style {style!r} not found in this document") from exc


# --------------------------------------------------------------------------- create / read


def create_document(
    path: str, title: str | None = None, paragraphs: list[str] | None = None, overwrite: bool = False
) -> dict[str, Any]:
    """Create a new .docx, optionally with a title (Heading 0/"Title") and initial paragraphs."""
    target = paths.resolve(path, must_exist=False)
    paths.require_extension(target, paths.DOCUMENT, "document")
    paths.ensure_can_create(target, overwrite)
    document = backend.new_document()
    if title:
        document.add_heading(title, level=0)
    for text in paragraphs or []:
        document.add_paragraph(text)
    document.save(str(target))
    return {"path": paths.display(target), "paragraphs": len(document.paragraphs)}


def read_document(path: str) -> dict[str, Any]:
    """Full plain text of the body plus paragraph and table counts."""
    with backend.open_for_read(path) as document:
        return {
            "text": "\n".join(p.text for p in document.paragraphs),
            "paragraph_count": len(document.paragraphs),
            "table_count": len(document.tables),
        }


def list_paragraphs(path: str, start: int = 0, end: int | None = None, include_empty: bool = True) -> dict[str, Any]:
    """List body paragraphs with index, style and text (start..end inclusive, 0-based)."""
    with backend.open_for_read(path) as document:
        items = document.paragraphs
        stop = len(items) if end is None else min(end + 1, len(items))
        result = [_para_dict(i, items[i]) for i in range(max(start, 0), stop)]
        if not include_empty:
            result = [p for p in result if p["text"].strip()]
        return {"paragraphs": result, "total": len(items)}


def read_paragraph(path: str, index: int) -> dict[str, Any]:
    """Read one body paragraph by 0-based index."""
    with backend.open_for_read(path) as document:
        return _para_dict(index, backend.paragraph_at(document, index))


def find_text(path: str, query: str, match: MatchMode = "contains", case_sensitive: bool = False) -> dict[str, Any]:
    """Find paragraphs and table cells whose text matches `query` (match: contains | exact | regex)."""
    with backend.open_for_read(path) as document:
        hits: list[dict[str, Any]] = []
        for i, p in enumerate(document.paragraphs):
            if _text_matches(p.text, query, match, case_sensitive):
                hits.append({"location": "paragraph", **_para_dict(i, p)})
        for t, table in enumerate(document.tables):
            for r, row in enumerate(table.rows):
                for c, cell in enumerate(row.cells):
                    if _text_matches(cell.text, query, match, case_sensitive):
                        hits.append({"location": "table", "table": t, "row": r, "column": c, "text": cell.text})
        return {"matches": hits}


def list_tables(path: str) -> dict[str, Any]:
    """List tables with their size and first row (often the header)."""
    with backend.open_for_read(path) as document:
        tables = []
        for i, table in enumerate(document.tables):
            rows = table.rows
            tables.append(
                {
                    "index": i,
                    "rows": len(rows),
                    "columns": len(table.columns),
                    "first_row": [cell.text for cell in rows[0].cells] if len(rows) else [],
                }
            )
        return {"tables": tables}


def read_table(path: str, table_index: int) -> dict[str, Any]:
    """Read a whole table as a list of rows of cell texts."""
    with backend.open_for_read(path) as document:
        table = backend.table_at(document, table_index)
        return {"index": table_index, "rows": [[cell.text for cell in row.cells] for row in table.rows]}


def _table_cell(document: Document, table_index: int, row: int, column: int):
    table = backend.table_at(document, table_index)
    if not 0 <= row < len(table.rows) or not 0 <= column < len(table.columns):
        raise InvalidReferenceError(
            f"Cell ({row}, {column}) out of range: table {table_index} is "
            f"{len(table.rows)}x{len(table.columns)} (0-based)"
        )
    return table.cell(row, column)


def read_table_cell(path: str, table_index: int, row: int, column: int) -> dict[str, Any]:
    """Read one table cell (all indexes 0-based)."""
    with backend.open_for_read(path) as document:
        return {
            "table": table_index,
            "row": row,
            "column": column,
            "text": _table_cell(document, table_index, row, column).text,
        }


# --------------------------------------------------------------------------- edit


def append_paragraph(path: str, text: str, style: str | None = None, output_path: str | None = None) -> dict[str, Any]:
    """Add a paragraph at the end of the document (optional style name, e.g. "List Bullet")."""
    with backend.open_for_write(path, output_path) as document:
        paragraph = document.add_paragraph(text)
        _apply_style(document, paragraph, style)
        return _para_dict(len(document.paragraphs) - 1, paragraph)


def add_heading(path: str, text: str, level: int = 1, output_path: str | None = None) -> dict[str, Any]:
    """Add a heading at the end of the document (level 0 = Title, 1-9 = Heading N)."""
    if not 0 <= level <= 9:
        raise InvalidReferenceError("Heading level must be between 0 and 9")
    with backend.open_for_write(path, output_path) as document:
        paragraph = document.add_heading(text, level=level)
        return _para_dict(len(document.paragraphs) - 1, paragraph)


def insert_paragraph(
    path: str,
    index: int,
    text: str,
    style: str | None = None,
    position: Literal["before", "after"] = "after",
    output_path: str | None = None,
) -> dict[str, Any]:
    """Insert a paragraph before or after the paragraph at `index`."""
    with backend.open_for_write(path, output_path) as document:
        anchor = backend.paragraph_at(document, index)
        new = document.add_paragraph(text)
        _apply_style(document, new, style)
        if position == "after":
            backend.move_after(anchor, new)
            new_index = index + 1
        else:
            backend.move_before(anchor, new)
            new_index = index
        return _para_dict(new_index, new)


def update_paragraph(
    path: str, index: int, text: str, style: str | None = None, output_path: str | None = None
) -> dict[str, Any]:
    """Replace the text of a paragraph (keeps the first run's formatting); optionally change its style."""
    with backend.open_for_write(path, output_path) as document:
        paragraph = backend.paragraph_at(document, index)
        previous = paragraph.text
        backend.set_paragraph_text(paragraph, text)
        _apply_style(document, paragraph, style)
        return {**_para_dict(index, paragraph), "previous": previous}


def delete_paragraph(path: str, index: int, output_path: str | None = None) -> dict[str, Any]:
    """Delete the paragraph at `index`."""
    with backend.open_for_write(path, output_path) as document:
        paragraph = backend.paragraph_at(document, index)
        deleted = paragraph.text
        backend.remove(paragraph)
        return {"deleted_index": index, "deleted_text": deleted, "paragraph_count": len(document.paragraphs)}


def replace_text(
    path: str,
    old: str,
    new: str,
    count: int | None = None,
    case_sensitive: bool = True,
    output_path: str | None = None,
) -> dict[str, Any]:
    """Replace text in body paragraphs and table cells. Formatting is kept when the text sits inside one
    run; when it spans runs with different formatting, the paragraph takes its first run's formatting."""
    if not old:
        raise InvalidReferenceError("`old` must not be empty")
    pattern = re.compile(re.escape(old), 0 if case_sensitive else re.IGNORECASE)
    remaining = count
    replaced = 0
    with backend.open_for_write(path, output_path) as document:
        for paragraph in _all_paragraphs(document):
            if remaining is not None and remaining <= 0:
                break
            original = paragraph.text
            total = len(pattern.findall(original))
            if not total:
                continue
            wanted = total if remaining is None else min(total, remaining)
            runs = paragraph.runs
            if sum(len(pattern.findall(run.text)) for run in runs) == total:
                # every match sits inside a single run: replace run by run, keeping formatting
                left = wanted
                for run in runs:
                    if left <= 0:
                        break
                    run.text, n = pattern.subn(new, run.text, count=left)
                    left -= n
            else:
                # some match spans runs: rewrite the paragraph text in its first run's formatting
                text, _ = pattern.subn(new, original, count=wanted)
                backend.set_paragraph_text(paragraph, text)
            replaced += wanted
            if remaining is not None:
                remaining -= wanted
        return {"replacements": replaced}


def write_table_cell(
    path: str, table_index: int, row: int, column: int, text: str, output_path: str | None = None
) -> dict[str, Any]:
    """Write text into a table cell (all indexes 0-based)."""
    with backend.open_for_write(path, output_path) as document:
        cell = _table_cell(document, table_index, row, column)
        previous = cell.text
        backend.set_paragraph_text(cell.paragraphs[0], text)
        for extra in cell.paragraphs[1:]:
            backend.remove(extra)
        return {"table": table_index, "row": row, "column": column, "text": text, "previous": previous}


def add_table(
    path: str,
    rows: list[list[str]],
    after_paragraph: int | None = None,
    style: str | None = "Table Grid",
    output_path: str | None = None,
) -> dict[str, Any]:
    """Add a table from a list of rows (first row is usually the header). Appended at the end,
    or placed right after paragraph `after_paragraph`."""
    if not rows or not any(rows):
        raise InvalidReferenceError("rows must contain at least one non-empty row")
    width = max(len(r) for r in rows)
    with backend.open_for_write(path, output_path) as document:
        anchor = backend.paragraph_at(document, after_paragraph) if after_paragraph is not None else None
        table = document.add_table(rows=len(rows), cols=width)
        if style:
            # style not present in this template: keep the default look
            with contextlib.suppress(KeyError):
                table.style = document.styles[style]
        for r, values in enumerate(rows):
            for c, value in enumerate(values):
                table.cell(r, c).text = "" if value is None else str(value)
        if anchor is not None:
            backend.move_after(anchor, table)
        index = next(i for i, t in enumerate(document.tables) if t._element is table._element)
        return {"table": index, "rows": len(rows), "columns": width}
