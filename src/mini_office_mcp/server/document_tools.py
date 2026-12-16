"""Document tools (Word / Google Docs compatible .docx)."""

from mcp.server.mcpserver import MCPServer

from mini_office_mcp.document import service as d
from mini_office_mcp.server.registry import READ_ONLY, WRITE, register

READ_TOOLS = [
    d.read_document,
    d.list_paragraphs,
    d.read_paragraph,
    d.find_text,
    d.list_tables,
    d.read_table,
    d.read_table_cell,
]

WRITE_TOOLS = [
    d.create_document,
    d.append_paragraph,
    d.add_heading,
    d.insert_paragraph,
    d.update_paragraph,
    d.delete_paragraph,
    d.replace_text,
    d.write_table_cell,
    d.add_table,
]


def register_document_tools(server: MCPServer) -> None:
    register(server, READ_TOOLS, READ_ONLY, prefix="docx_")
    register(server, WRITE_TOOLS, WRITE, prefix="docx_")
