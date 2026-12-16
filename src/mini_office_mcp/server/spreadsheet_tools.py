"""Spreadsheet tools (Excel / Google Sheets compatible .xlsx)."""

from mcp.server.mcpserver import MCPServer

from mini_office_mcp.server.registry import READ_ONLY, WRITE, register
from mini_office_mcp.spreadsheet import service as s

READ_TOOLS = [
    s.list_sheets,
    s.get_sheet_info,
    s.read_cell,
    s.read_row,
    s.read_column,
    s.read_range,
    s.find_rows,
    s.find_cells,
    s.compare_cells,
    s.sum_column,
]

WRITE_TOOLS = [
    s.create_workbook,
    s.add_sheet,
    s.delete_sheet,
    s.write_cell,
    s.write_row,
    s.append_row,
    s.find_and_write,
]


def register_spreadsheet_tools(server: MCPServer) -> None:
    register(server, READ_TOOLS, READ_ONLY, prefix="xlsx_")
    register(server, WRITE_TOOLS, WRITE, prefix="xlsx_")
