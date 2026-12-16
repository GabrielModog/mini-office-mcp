"""mini-office-mcp: small, composable tools for Word (.docx) and Excel (.xlsx) files.

The ``core``, ``spreadsheet`` and ``document`` packages have no MCP dependency and can be
used as a plain library; ``server`` exposes them as MCP tools.
"""

__version__ = "0.1.0"


def main() -> None:
    """Console entry point: run the MCP server over stdio."""
    from mini_office_mcp.server.app import run

    run()
