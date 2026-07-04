"""Worksheet management tools."""

from ..app import mcp
from ..errors import ExcelMCPError
from ..ranges import resolve_sheet
from ..session import manager


@mcp.tool()
def list_sheets(session_id: str) -> list[dict]:
    """List all sheets in the workbook, in tab order."""
    wb = manager.get(session_id).workbook
    return [
        {
            "name": ws.title,
            "index": i,
            "used_range": ws.dimensions,
            "is_active": ws is wb.active,
        }
        for i, ws in enumerate(wb.worksheets)
    ]


@mcp.tool()
def add_sheet(session_id: str, name: str, index: int | None = None) -> dict:
    """Add a new empty sheet. index 0 puts it first; omit to append at the end."""
    session = manager.get(session_id)
    wb = session.workbook
    if name in wb.sheetnames:
        raise ExcelMCPError(f"Sheet '{name}' already exists. Existing: {wb.sheetnames}")
    ws = wb.create_sheet(title=name, index=index)
    session.dirty = True
    return {"created": ws.title, "sheets": wb.sheetnames}


@mcp.tool()
def delete_sheet(session_id: str, name: str) -> dict:
    """Delete a sheet and all its data. A workbook must keep at least one sheet."""
    session = manager.get(session_id)
    wb = session.workbook
    ws = resolve_sheet(wb, name)
    if len(wb.sheetnames) == 1:
        raise ExcelMCPError(
            "Cannot delete the only sheet in the workbook. Add another sheet first."
        )
    wb.remove(ws)
    session.dirty = True
    return {"deleted": name, "sheets": wb.sheetnames}


@mcp.tool()
def rename_sheet(session_id: str, name: str, new_name: str) -> dict:
    """Rename a sheet. Note: formulas referencing the old name are not rewritten."""
    session = manager.get(session_id)
    wb = session.workbook
    ws = resolve_sheet(wb, name)
    if new_name in wb.sheetnames and new_name != name:
        raise ExcelMCPError(f"Sheet '{new_name}' already exists. Existing: {wb.sheetnames}")
    ws.title = new_name
    session.dirty = True
    return {"renamed": {"from": name, "to": ws.title}, "sheets": wb.sheetnames}


@mcp.tool()
def copy_sheet(session_id: str, name: str, new_name: str | None = None) -> dict:
    """Duplicate a sheet within the workbook, including values and formatting."""
    session = manager.get(session_id)
    wb = session.workbook
    ws = resolve_sheet(wb, name)
    copy = wb.copy_worksheet(ws)
    if new_name:
        if new_name in wb.sheetnames:
            raise ExcelMCPError(
                f"Sheet '{new_name}' already exists. Existing: {wb.sheetnames}"
            )
        copy.title = new_name
    session.dirty = True
    return {"copied": {"from": name, "to": copy.title}, "sheets": wb.sheetnames}


@mcp.tool()
def set_active_sheet(session_id: str, name: str) -> dict:
    """Set which sheet unqualified ranges like 'A1:C10' refer to."""
    session = manager.get(session_id)
    wb = session.workbook
    ws = resolve_sheet(wb, name)
    wb.active = wb.index(ws)
    session.dirty = True
    return {"active_sheet": wb.active.title}
