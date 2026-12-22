"""Formula recalculation via desktop Excel (Windows COM bridge).

openpyxl stores formulas without computing them. These tools drive a hidden
Excel instance to calculate and cache results in the file. They need
Microsoft Excel on Windows plus pywin32 (install with: uv sync --extra com);
they are always registered so clients can discover them, and fail with
guidance on machines without Excel.
"""

import sys
from contextlib import contextmanager

from openpyxl import load_workbook

from ..app import mcp
from ..errors import ExcelMCPError
from ..ranges import parse_range
from ..session import manager
from ..storage import version
from .data import _to_json_value, apply_read_cap


def _com_modules():
    """Return (pythoncom, win32com.client), or raise with setup guidance."""
    if sys.platform != "win32":
        raise ExcelMCPError(
            "This tool needs Microsoft Excel on Windows; this server is "
            "running on a different OS. Formulas are still stored correctly "
            "and Excel will calculate them when the file is opened."
        )
    try:
        import pythoncom
        import win32com.client
    except ImportError:
        raise ExcelMCPError(
            "pywin32 is not installed. Install the COM bridge with: "
            "uv sync --extra com"
        ) from None
    return pythoncom, win32com.client


@contextmanager
def hidden_excel():
    """A hidden, isolated Excel COM instance that is always cleaned up."""
    pythoncom, com_client = _com_modules()
    pythoncom.CoInitialize()
    try:
        try:
            excel = com_client.DispatchEx("Excel.Application")
        except Exception as e:
            raise ExcelMCPError(
                f"Could not start Excel via COM ({e}). "
                "Is Microsoft Excel installed on this machine?"
            ) from None
        excel.Visible = False
        excel.DisplayAlerts = False
        try:
            yield excel
        finally:
            excel.Quit()
            del excel
    finally:
        pythoncom.CoUninitialize()


@mcp.tool()
def recalculate_workbook(session_id: str) -> dict:
    """Recalculate all formulas using a hidden desktop Excel instance and
    cache the results in the file, so read_calculated_range can return
    computed values.

    Saves the session to disk first (flushing pending edits), then opens the
    file invisibly in Excel, recalculates, and saves. The in-memory session
    keeps formulas as text; only the file on disk gains cached results.
    Requires Microsoft Excel on Windows (uv sync --extra com).
    """
    _com_modules()  # fail fast with guidance before touching the file
    session = manager.save(session_id)  # Excel must see the latest edits

    with hidden_excel() as excel:
        excel.AutomationSecurity = 3
        wb = excel.Workbooks.Open(str(session.path), UpdateLinks=0)
        try:
            excel.CalculateFullRebuild()
            wb.Save()
            session.baseline = version(session.path)
        finally:
            wb.Close(SaveChanges=False)
            del wb, excel

    return {
        "recalculated": str(session.path),
        "hint": "Use read_calculated_range to read the computed values.",
    }


@mcp.tool()
def read_calculated_range(session_id: str, range: str) -> dict:
    """Read computed formula results (cached values) from the saved file.

    Reads the last saved copy on disk, so run recalculate_workbook first —
    formula cells that were never calculated come back null with a hint.
    Non-formula cells return their stored values as usual. Truncates at
    10,000 cells with a next_range cursor, like read_range.
    """
    session = manager.get(session_id)
    if not session.path.is_file():
        raise ExcelMCPError(
            f"'{session.path}' has not been saved yet. "
            "Call save_workbook, then recalculate_workbook."
        )
    cached_wb = load_workbook(session.path, data_only=True)
    rng = parse_range(cached_wb, range)
    truncated, next_range = apply_read_cap(rng)
    values = [[_to_json_value(cell.value) for cell in row] for row in rng.iter_rows()]

    # a formula cell reads as None until Excel has calculated and saved it
    stale = False
    try:
        live_ws = session.workbook[rng.sheet.title]
        for r_off, row in enumerate(values):
            for c_off, value in enumerate(row):
                if value is None:
                    live = live_ws.cell(
                        row=rng.min_row + r_off, column=rng.min_col + c_off
                    ).value
                    if isinstance(live, str) and live.startswith("="):
                        stale = True
                        break
            if stale:
                break
    except KeyError:
        pass  # sheet renamed in memory since last save; skip staleness check

    result = {
        "range": rng.a1,
        "values": values,
        "truncated": truncated,
        "from_last_save": True,
    }
    if next_range:
        result["next_range"] = next_range
    if stale or session.dirty:
        result["hint"] = (
            "Some formulas have no cached result or the session has unsaved "
            "changes. Call recalculate_workbook to refresh."
        )
    return result
