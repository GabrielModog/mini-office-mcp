"""Thin wrapper over python-docx: open/save and low-level element moves."""

from __future__ import annotations

from collections.abc import Iterator
from contextlib import contextmanager
from pathlib import Path

import docx
from docx.document import Document
from docx.table import Table
from docx.text.paragraph import Paragraph

from mini_office_mcp.core import paths
from mini_office_mcp.core.errors import InvalidReferenceError, UnsupportedFormatError


def _load(path: Path) -> Document:
    try:
        return docx.Document(str(path))
    except Exception as exc:
        raise UnsupportedFormatError(f"Could not open {path.name} as a Word document: {exc}") from exc


@contextmanager
def open_for_read(path: str) -> Iterator[Document]:
    resolved = paths.resolve(path)
    paths.require_extension(resolved, paths.DOCUMENT, "document")
    yield _load(resolved)


@contextmanager
def open_for_write(path: str, output_path: str | None = None) -> Iterator[Document]:
    """Open a document for editing and save it on success (to ``output_path`` if given)."""
    source = paths.resolve(path)
    paths.require_extension(source, paths.DOCUMENT, "document")
    target = paths.resolve(output_path, must_exist=False) if output_path else source
    paths.require_extension(target, paths.DOCUMENT, "document")
    document = _load(source)
    yield document
    target.parent.mkdir(parents=True, exist_ok=True)
    document.save(str(target))


def new_document() -> Document:
    return docx.Document()


def paragraph_at(document: Document, index: int) -> Paragraph:
    items = document.paragraphs
    if not 0 <= index < len(items):
        raise InvalidReferenceError(f"Paragraph index {index} out of range (document has {len(items)}; 0-based)")
    return items[index]


def table_at(document: Document, index: int) -> Table:
    items = document.tables
    if not 0 <= index < len(items):
        raise InvalidReferenceError(f"Table index {index} out of range (document has {len(items)}; 0-based)")
    return items[index]


def move_after(anchor: Paragraph | Table, element: Paragraph | Table) -> None:
    """Move a newly appended block right after ``anchor`` in the body."""
    anchor._element.addnext(element._element)


def move_before(anchor: Paragraph | Table, element: Paragraph | Table) -> None:
    anchor._element.addprevious(element._element)


def remove(element: Paragraph | Table) -> None:
    node = element._element
    node.getparent().remove(node)


def set_paragraph_text(paragraph: Paragraph, text: str) -> None:
    """Replace a paragraph's text, keeping the formatting of its first run."""
    runs = paragraph.runs
    if not runs:
        paragraph.add_run(text)
        return
    runs[0].text = text
    for run in runs[1:]:
        remove(run)  # type: ignore[arg-type]
