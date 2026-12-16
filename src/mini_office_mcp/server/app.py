"""MCP server entry point (stdio)."""

from mcp.server.mcpserver import MCPServer

from mini_office_mcp import __version__
from mini_office_mcp.core import paths
from mini_office_mcp.server.document_tools import register_document_tools
from mini_office_mcp.server.spreadsheet_tools import register_spreadsheet_tools

INSTRUCTIONS = """\
Small tools for local Office files. Combine them to build your own workflows.
- xlsx_* tools: spreadsheets. Read .xlsx/.xlsm (and .xls/.xlsb/.ods when python-calamine is installed);
  write .xlsx/.xlsm. Rows/columns are 1-based. A column is a letter ("C"), an index (3) or, with
  header_row, a header name. Writes save in place unless output_path is given.
- docx_* tools: Word documents (.docx). Paragraph/table/row/column indexes are 0-based.
  Legacy .doc is not supported: save as .docx first.
Files are standard OOXML, so they also open in Google Docs / Google Sheets.
"""


def build_instructions() -> str:
    root = paths.allowed_root()
    if root is None:
        return INSTRUCTIONS
    return (
        f"{INSTRUCTIONS}Files are only accessible inside {paths.display(root)}; paths outside it are rejected. "
        "Relative paths are resolved against that folder.\n"
    )


def build_server() -> MCPServer:
    server = MCPServer(name="mini-office", version=__version__, instructions=build_instructions())
    register_spreadsheet_tools(server)
    register_document_tools(server)
    return server


mcp = build_server()


def run() -> None:
    mcp.run("stdio")


if __name__ == "__main__":
    run()
