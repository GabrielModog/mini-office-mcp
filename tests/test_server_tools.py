import pytest
from mcp import Client

from mini_office_mcp.server.app import build_server

pytestmark = pytest.mark.anyio


@pytest.fixture
def anyio_backend():
    return "asyncio"


async def test_lists_all_tools():
    async with Client(build_server()) as client:
        tools = {t.name: t for t in (await client.list_tools()).tools}
    assert {"xlsx_sum_column", "xlsx_find_and_write", "docx_replace_text", "docx_read_table"} <= tools.keys()
    assert tools["xlsx_read_row"].annotations.read_only_hint is True
    assert tools["xlsx_write_cell"].annotations.read_only_hint is False


async def test_spreadsheet_workflow(tmp_path):
    path = str(tmp_path / "w.xlsx")
    async with Client(build_server()) as client:
        await client.call_tool("xlsx_create_workbook", {"path": path})
        await client.call_tool("xlsx_append_row", {"path": path, "values": ["Item", "Qty"]})
        await client.call_tool("xlsx_append_row", {"path": path, "values": ["a", 2]})
        await client.call_tool("xlsx_append_row", {"path": path, "values": ["b", 3]})
        total = await client.call_tool("xlsx_sum_column", {"path": path, "column": "Qty", "header_row": 1})
        assert total.structured_content["sum"] == 5
        await client.call_tool(
            "xlsx_find_and_write",
            {"path": path, "match_column": "A", "match_value": "b", "target_column": "C", "value": 2},
        )
        cmp = await client.call_tool("xlsx_compare_cells", {"path": path, "cell_a": "B2", "cell_b": "C3"})
        assert cmp.structured_content["equal"] is True


async def test_errors_are_readable(tmp_path):
    async with Client(build_server()) as client:
        result = await client.call_tool("xlsx_list_sheets", {"path": str(tmp_path / "nope.xlsx")})
        assert result.is_error
        assert "File not found" in result.content[0].text


async def test_document_workflow(tmp_path):
    path = str(tmp_path / "w.docx")
    async with Client(build_server()) as client:
        await client.call_tool("docx_create_document", {"path": path, "title": "T"})
        await client.call_tool("docx_append_paragraph", {"path": path, "text": "hello world"})
        await client.call_tool("docx_replace_text", {"path": path, "old": "world", "new": "there"})
        doc = await client.call_tool("docx_read_document", {"path": path})
        assert doc.structured_content["text"] == "T\nhello there"
