"""Workbook lifecycle tools: open, create, save, close, inspect."""

from ..app import mcp
from ..session import manager


def _session_info(session) -> dict:
    wb = session.workbook
    return {
        "session_id": session.session_id,
        "path": str(session.path),
        "sheets": wb.sheetnames,
        "active_sheet": wb.active.title,
        "unsaved_changes": session.dirty,
    }


@mcp.tool()
def open_workbook(path: str) -> dict:
    """Open an existing Excel file (.xlsx or .xlsm) for reading and editing.

    Returns a session_id that every other tool requires. Changes are kept in
    memory until save_workbook is called. Use an absolute file path.
    """
    return _session_info(manager.open(path))


@mcp.tool()
def create_workbook(path: str, overwrite: bool = False) -> dict:
    """Create a new Excel workbook at the given absolute path.

    The file is not written to disk until save_workbook. Fails if the file
    already exists unless overwrite=True. Returns a session_id for editing.
    """
    return _session_info(manager.create(path, overwrite=overwrite))


@mcp.tool()
def save_workbook(session_id: str) -> dict:
    """Write the workbook's in-memory changes to its file on disk."""
    session = manager.save(session_id)
    return {"saved": True, "path": str(session.path)}


@mcp.tool()
def save_workbook_as(session_id: str, new_path: str) -> dict:
    """Save the workbook to a new absolute path; the session then points at that file."""
    session = manager.save(session_id, new_path)
    return {"saved": True, "path": str(session.path)}


@mcp.tool()
def close_workbook(session_id: str, discard_changes: bool = False) -> dict:
    """Close a workbook session and free its memory.

    Refuses to close if there are unsaved changes, unless discard_changes=True.
    """
    session = manager.close(session_id, discard_changes=discard_changes)
    return {"closed": True, "path": str(session.path)}


@mcp.tool()
def list_open_workbooks() -> list[dict]:
    """List all currently open workbook sessions with their session_ids."""
    return [_session_info(s) for s in manager.list()]


@mcp.tool()
def get_workbook_info(session_id: str) -> dict:
    """Get workbook details: sheet names plus each sheet's used-range dimensions."""
    session = manager.get(session_id)
    info = _session_info(session)
    info["sheet_details"] = [
        {
            "name": ws.title,
            "used_range": ws.dimensions,
            "rows": ws.max_row,
            "columns": ws.max_column,
        }
        for ws in session.workbook.worksheets
    ]
    return info
