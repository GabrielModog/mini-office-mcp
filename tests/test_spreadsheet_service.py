import openpyxl
import pytest

from mini_office_mcp.core.errors import (
    FileExistsError_,
    InvalidReferenceError,
    NotFoundError,
    UnsupportedFormatError,
)
from mini_office_mcp.spreadsheet import service as s


def test_create_and_list(tmp_path):
    path = str(tmp_path / "new.xlsx")
    s.create_workbook(path, sheets=["A", "B"])
    assert s.list_sheets(path)["sheets"] == ["A", "B"]
    with pytest.raises(FileExistsError_):
        s.create_workbook(path)
    s.create_workbook(path, overwrite=True)
    assert s.get_sheet_info(path)["max_row"] == 0


def test_sheet_info(xlsx):
    info = s.get_sheet_info(xlsx)
    assert info["sheet"] == "Sales"
    assert info["dimension"] == "A1:D6"
    assert info["header"] == ["Product", "Qty", "Price", "Status"]


def test_read_cell_variants(xlsx):
    assert s.read_cell(xlsx, cell="B2")["value"] == 10
    assert s.read_cell(xlsx, row=3, column="A")["value"] == "Banana"
    assert s.read_cell(xlsx, row=3, column=3)["value"] == 0.25
    assert s.read_cell(xlsx, row=4, column="price", header_row=1)["value"] == 3
    assert s.read_cell(xlsx, cell="B2", sheet="Other")["value"] == "apple"
    with pytest.raises(NotFoundError):
        s.read_cell(xlsx, cell="A1", sheet="Missing")
    with pytest.raises(InvalidReferenceError):
        s.read_cell(xlsx)


def test_read_row_column_range(xlsx):
    assert s.read_row(xlsx, 2)["values"] == ["Apple", 10, 1.5, "ok"]
    assert s.read_row(xlsx, 2, header_row=1)["record"]["Qty"] == 10
    assert s.read_row(xlsx, 2, start_column="B", end_column="C")["values"] == [10, 1.5]
    assert s.read_column(xlsx, "A")["values"][:2] == ["Product", "Apple"]
    col = s.read_column(xlsx, "Qty", header_row=1)
    assert col["start_row"] == 2 and col["values"] == [10, 5, 7, 2, "n/a"]
    assert s.read_range(xlsx, "A2:B3")["rows"] == [["Apple", 10], ["Banana", 5]]


def test_find(xlsx):
    assert s.find_rows(xlsx, "D", "ok")["rows"] == [2, 3, 5]
    assert s.find_rows(xlsx, "Status", "OK", header_row=1, limit=2)["rows"] == [2, 3]
    assert s.find_rows(xlsx, "A", "an", match="contains")["rows"] == [3, 5]  # Banana, Durian
    assert s.find_rows(xlsx, "B", "7")["rows"] == [4]  # numeric match across types
    cells = s.find_cells(xlsx, "apple", match="contains")["cells"]
    assert [c["cell"] for c in cells] == ["A2"]


def test_compare(xlsx):
    assert s.compare_cells(xlsx, "A1", "B2", sheet_b="Other")["equal"] is False
    assert s.compare_cells(xlsx, "B2", "A1", sheet_b="Other")["equal"] is True  # 10 == 10
    assert s.compare_cells(xlsx, "A2", "B2", sheet_a="Sales", sheet_b="Other", case_sensitive=False)["equal"]


def test_sum_column(xlsx):
    result = s.sum_column(xlsx, "B", skip_rows=1)
    assert result["sum"] == 24 and result["count"] == 4 and result["non_numeric_rows"] == [6]
    assert s.sum_column(xlsx, "Qty", header_row=1)["sum"] == 24
    assert s.sum_column(xlsx, "B", start_row=2, step=2)["sum"] == 17  # rows 2, 4, 6
    assert s.sum_column(xlsx, "B", start_row=2, exclude_rows=[3])["sum"] == 19
    assert s.sum_column(xlsx, "C", start_row=2, end_row=3)["sum"] == 1.75
    with pytest.raises(InvalidReferenceError):
        s.sum_column(xlsx, "B", step=0)


def test_writes(xlsx, tmp_path):
    s.write_cell(xlsx, 99, cell="B2")
    assert s.read_cell(xlsx, cell="B2")["value"] == 99
    s.write_cell(xlsx, "x", row=7, column="Status", header_row=1)
    assert s.read_cell(xlsx, cell="D7")["value"] == "x"
    s.write_row(xlsx, 8, ["a", "b"], start_column="C")
    assert s.read_range(xlsx, "C8:D8")["rows"] == [["a", "b"]]
    assert s.append_row(xlsx, ["Fig", 1])["row"] == 9

    out = str(tmp_path / "copy.xlsx")
    s.write_cell(xlsx, "copy", cell="A1", output_path=out)
    assert s.read_cell(out, cell="A1")["value"] == "copy"
    assert s.read_cell(xlsx, cell="A1")["value"] == "Product"


def test_find_and_write(xlsx):
    result = s.find_and_write(xlsx, "Product", "cherry", "Status", "done", header_row=1)
    assert result["updated"][0]["cell"] == "D4" and result["updated"][0]["previous"] == "pending"
    result = s.find_and_write(xlsx, "D", "ok", "E", "checked", first_only=False)
    assert [u["row"] for u in result["updated"]] == [2, 3, 5]
    with pytest.raises(NotFoundError):
        s.find_and_write(xlsx, "A", "Nope", "B", 1)


def test_formulas_preserved(tmp_path):
    path = str(tmp_path / "f.xlsx")
    s.create_workbook(path)
    s.write_row(path, 1, [1, 2, "=A1+B1"])
    s.write_cell(path, 5, cell="A2")  # rewrite must keep the formula
    assert s.read_cell(path, cell="C1", formulas=True)["value"] == "=A1+B1"
    assert openpyxl.load_workbook(path)["Sheet1"]["C1"].value == "=A1+B1"


def test_sheets_add_delete(xlsx):
    assert s.add_sheet(xlsx, "New", index=0)["sheets"][0] == "New"
    assert "Other" not in s.delete_sheet(xlsx, "Other")["sheets"]


def test_formats(tmp_path, xlsx):
    doc = tmp_path / "a.doc"
    doc.write_bytes(b"x")
    with pytest.raises(UnsupportedFormatError):
        s.list_sheets(str(doc))
    with pytest.raises(NotFoundError):
        s.list_sheets(str(tmp_path / "missing.xlsx"))
    with pytest.raises(UnsupportedFormatError):
        s.write_cell(xlsx, 1, cell="A1", output_path=str(tmp_path / "out.xls"))


def test_root_restriction(xlsx, tmp_path, monkeypatch):
    monkeypatch.setenv("MINI_OFFICE_ROOT", str(tmp_path / "sub"))
    with pytest.raises(Exception, match="outside the allowed folder"):
        s.list_sheets(xlsx)


def test_calamine_backend(xlsx, tmp_path):
    pytest.importorskip("python_calamine")
    from mini_office_mcp.spreadsheet.calamine_backend import CalamineWorkbook

    wb = CalamineWorkbook.__new__(CalamineWorkbook)
    CalamineWorkbook.__init__(wb, __import__("pathlib").Path(xlsx))
    sheet = wb.sheet("Sales")
    assert sheet.max_row == 6 and sheet.get(2, 2) == 10.0 and sheet.get(6, 3) is None
