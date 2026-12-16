from pathlib import Path

import docx
import openpyxl
import pytest


@pytest.fixture
def xlsx(tmp_path: Path) -> str:
    """Sales sheet: header row + 4 data rows + a text row, and a second sheet."""
    path = tmp_path / "sales.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sales"
    ws.append(["Product", "Qty", "Price", "Status"])
    ws.append(["Apple", 10, 1.5, "ok"])
    ws.append(["Banana", 5, 0.25, "ok"])
    ws.append(["Cherry", 7, 3, "pending"])
    ws.append(["Durian", 2, 10, "ok"])
    ws.append(["Notes", "n/a", None, None])
    other = wb.create_sheet("Other")
    other["A1"] = 10
    other["B2"] = "apple"
    wb.save(path)
    return str(path)


@pytest.fixture
def docx_file(tmp_path: Path) -> str:
    path = tmp_path / "report.docx"
    d = docx.Document()
    d.add_heading("Report", level=1)
    d.add_paragraph("First paragraph about apples.")
    p = d.add_paragraph("Mixed ")
    p.add_run("bold").bold = True
    p.add_run(" text with apples.")
    d.add_paragraph("Last paragraph.")
    t = d.add_table(rows=2, cols=2)
    t.cell(0, 0).text = "Name"
    t.cell(0, 1).text = "Value"
    t.cell(1, 0).text = "apples"
    t.cell(1, 1).text = "3"
    d.save(path)
    return str(path)
