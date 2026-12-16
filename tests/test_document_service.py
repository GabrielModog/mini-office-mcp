import docx
import pytest

from mini_office_mcp.core.errors import InvalidReferenceError, NotFoundError, UnsupportedFormatError
from mini_office_mcp.document import service as d


def test_create_and_read(tmp_path):
    path = str(tmp_path / "new.docx")
    d.create_document(path, title="Hello", paragraphs=["one", "two"])
    doc = d.read_document(path)
    assert doc["text"] == "Hello\none\ntwo"
    assert doc["paragraph_count"] == 3


def test_list_and_read(docx_file):
    items = d.list_paragraphs(docx_file)["paragraphs"]
    assert items[0] == {"index": 0, "style": "Heading 1", "text": "Report"}
    assert d.read_paragraph(docx_file, 2)["text"] == "Mixed bold text with apples."
    assert len(d.list_paragraphs(docx_file, start=1, end=2)["paragraphs"]) == 2
    with pytest.raises(InvalidReferenceError):
        d.read_paragraph(docx_file, 99)


def test_find(docx_file):
    hits = d.find_text(docx_file, "APPLES")["matches"]
    assert [h["location"] for h in hits] == ["paragraph", "paragraph", "table"]
    assert d.find_text(docx_file, "Last paragraph.", match="exact")["matches"][0]["index"] == 3


def test_tables(docx_file):
    assert d.list_tables(docx_file)["tables"][0]["first_row"] == ["Name", "Value"]
    assert d.read_table(docx_file, 0)["rows"] == [["Name", "Value"], ["apples", "3"]]
    d.write_table_cell(docx_file, 0, 1, 1, "4")
    assert d.read_table_cell(docx_file, 0, 1, 1)["text"] == "4"
    with pytest.raises(InvalidReferenceError):
        d.read_table_cell(docx_file, 0, 5, 0)
    result = d.add_table(docx_file, [["a", "b"], ["c"]], after_paragraph=0)
    assert result["table"] == 0  # placed before the original table
    assert d.read_table(docx_file, 0)["rows"] == [["a", "b"], ["c", ""]]


def test_paragraph_edits(docx_file):
    d.insert_paragraph(docx_file, 0, "After title")
    assert d.read_paragraph(docx_file, 1)["text"] == "After title"
    d.insert_paragraph(docx_file, 0, "Before title", position="before")
    assert d.read_paragraph(docx_file, 0)["text"] == "Before title"
    d.update_paragraph(docx_file, 0, "Updated")
    assert d.read_paragraph(docx_file, 0)["text"] == "Updated"
    deleted = d.delete_paragraph(docx_file, 0)
    assert deleted["deleted_text"] == "Updated"
    d.append_paragraph(docx_file, "bullet", style="List Bullet")
    d.add_heading(docx_file, "Section", level=2)
    last = d.list_paragraphs(docx_file)["paragraphs"][-2:]
    assert [(p["style"], p["text"]) for p in last] == [("List Bullet", "bullet"), ("Heading 2", "Section")]
    with pytest.raises(NotFoundError):
        d.append_paragraph(docx_file, "x", style="No Such Style")


def test_replace_text_keeps_formatting(docx_file):
    assert d.replace_text(docx_file, "apples", "pears")["replacements"] == 3
    paragraph = docx.Document(docx_file).paragraphs[2]
    assert paragraph.text == "Mixed bold text with pears."
    assert paragraph.runs[1].bold is True  # untouched run keeps formatting


def test_replace_across_runs_and_count(docx_file):
    assert d.replace_text(docx_file, "Mixed bold", "Plain")["replacements"] == 1
    assert d.read_paragraph(docx_file, 2)["text"] == "Plain text with apples."
    assert d.replace_text(docx_file, "APPLES", "x", count=1, case_sensitive=False)["replacements"] == 1
    assert d.read_paragraph(docx_file, 1)["text"] == "First paragraph about x."
    assert d.replace_text(docx_file, "a", "aa", count=2)["replacements"] == 2


def test_output_path_and_formats(docx_file, tmp_path):
    out = str(tmp_path / "out.docx")
    d.append_paragraph(docx_file, "only in copy", output_path=out)
    assert d.read_document(out)["text"].endswith("only in copy")
    assert not d.read_document(docx_file)["text"].endswith("only in copy")
    legacy = tmp_path / "old.doc"
    legacy.write_bytes(b"x")
    with pytest.raises(UnsupportedFormatError, match="save it as .docx"):
        d.read_document(str(legacy))
