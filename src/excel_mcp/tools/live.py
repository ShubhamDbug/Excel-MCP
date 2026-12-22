"""Live-Excel tools (Windows COM): open visibly, export PDF, run macros.

Like the calc tools, these need Microsoft Excel on Windows plus pywin32
(uv sync --extra com) and fail with setup guidance elsewhere.
"""

from openpyxl import load_workbook
import os
from ..storage import version

from ..app import mcp
from ..errors import ExcelMCPError, InvalidPathError
from ..session import manager, validate_file_path
from .calc import _com_modules, hidden_excel


@mcp.tool()
def open_in_excel(session_id: str) -> dict:
    """Open the workbook in a visible Excel window for the user to see.

    Saves the session first so Excel shows the latest edits. Edits the user
    then makes in Excel do NOT flow back into this session — to continue
    editing here afterwards, have the user save and close Excel, then
    close_workbook and open_workbook again to reload.
    """
    pythoncom, com_client = _com_modules()
    session = manager.save(session_id)

    pythoncom.CoInitialize()
    try:
        try:
            excel = com_client.Dispatch("Excel.Application")  # reuse user's Excel
        except Exception as e:
            raise ExcelMCPError(
                f"Could not start Excel via COM ({e}). "
                "Is Microsoft Excel installed on this machine?"
            ) from None
        excel.Visible = True
        previous = excel.AutomationSecurity
        try:
            excel.AutomationSecurity = 3
            excel.Workbooks.Open(str(session.path), UpdateLinks=0)
        finally:
            excel.AutomationSecurity = previous
    finally:
        pythoncom.CoUninitialize()
    return {
        "opened": str(session.path),
        "note": "Edits made in Excel will not appear in this session; "
                "reload with open_workbook after the user saves and closes.",
    }


@mcp.tool()
def export_pdf(
    session_id: str,
    pdf_path: str,
    sheet: str | None = None,
    overwrite: bool = False,
) -> dict:
    """Export the workbook (or one sheet) to a PDF file via Excel.

    Saves the session first. Requires Microsoft Excel on Windows
    (uv sync --extra com).
    """
    _com_modules()  # fail fast with guidance
    path = validate_file_path(pdf_path, {".pdf"}, must_exist=False)
    if path.exists() and not overwrite:
        raise InvalidPathError(
            f"File already exists: {path}. Pass overwrite=True to replace it."
        )
    session = manager.get(session_id)
    if sheet is not None and sheet not in session.workbook.sheetnames:
        raise ExcelMCPError(
            f"Sheet '{sheet}' not found. Available sheets: "
            f"{', '.join(session.workbook.sheetnames)}"
        )
    manager.save(session_id)

    with hidden_excel() as excel:
        excel.EnableEvents = False
        excel.AutomationSecurity = 3
        excel.ScreenUpdating = False
        wb = excel.Workbooks.Open(str(session.path), UpdateLinks=0, ReadOnly=True)
        try:
            target = wb.Worksheets(sheet) if sheet is not None else wb
            target.ExportAsFixedFormat(0, str(path))  # 0 = xlTypePDF
        finally:
            wb.Close(SaveChanges=False)
            target = wb = None
            del excel
    return {"pdf": str(path), "scope": sheet or "whole workbook"}


@mcp.tool()
def run_macro(session_id: str, macro_name: str, args: list | None = None) -> dict:
    """Run a VBA macro in the workbook via Excel, then reload the session so
    changes the macro made are visible to the other tools.

    Only .xlsm workbooks can hold macros. macro_name is the procedure name
    (e.g. 'FormatReport' or 'Module1.FormatReport'); args are passed through.
    The workbook is saved after the macro runs. Requires Microsoft Excel on
    Windows (uv sync --extra com), and macros must be trusted for automation.
    """
    session = manager.get(session_id)
    if session.path.suffix.lower() != ".xlsm":
        raise ExcelMCPError(
            f"'{session.path.name}' is not macro-enabled. Macros need a .xlsm "
            "file containing the trusted VBA procedure. Open that .xlsm with open_workbook."
        )
    if os.getenv("EXCEL_MCP_ALLOW_MACROS") != "1":
        raise ExcelMCPError("MACROS_DISABLED: run_macro requires EXCEL_MCP_ALLOW_MACROS=1 on a trusted server.")
    _com_modules()
    manager.save(session_id)

    with hidden_excel() as excel:
        wb = excel.Workbooks.Open(str(session.path), UpdateLinks=0)
        try:
            qualified = "'" + wb.Name.replace("'", "''") + "'!" + macro_name
            result = excel.Run(qualified, *(args or []))
            wb.Save()
            session.baseline = version(session.path)
        except Exception as e:
            raise ExcelMCPError(
                f"Macro '{macro_name}' failed: {e}. Check the macro name "
                "(list them in Excel under Developer > Macros) and that "
                "macros are allowed to run."
            ) from None
        finally:
            wb.Close(SaveChanges=False)
            del wb, excel

    # the macro may have changed the file; refresh the in-memory session
    session.workbook = load_workbook(session.path, keep_vba=True)
    session.dirty = False

    if result is not None and not isinstance(result, (str, int, float, bool)):
        result = str(result)
    return {"macro": macro_name, "result": result, "session_reloaded": True}
