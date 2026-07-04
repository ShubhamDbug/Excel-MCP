"""Shared FastMCP application instance. Tool modules import `mcp` from here."""

from mcp.server.fastmcp import FastMCP

mcp = FastMCP(
    "excel",
    instructions=(
        "Excel workbook operations. Workflow: open_workbook (or create_workbook) "
        "returns a session_id; pass it to every other tool; changes stay in memory "
        "until save_workbook; finish with close_workbook. Ranges use A1 notation, "
        "optionally sheet-qualified: 'A1', 'A1:C10', 'Sheet1!A1:C10'."
    ),
)
