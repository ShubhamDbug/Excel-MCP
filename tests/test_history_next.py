from pathlib import Path

import pytest

from excel_mcp.errors import ExcelMCPError
from excel_mcp.history import history
from excel_mcp.tools.data import read_cell, write_cell
from excel_mcp.tools.history import redo_change, undo_change
from excel_mcp.tools.workbook import save_workbook
from excel_mcp.tools.workbook import save_workbook_as


def test_save_as_history_preserves_both_files(session_id, xlsx_path, tmp_path):
    copy = tmp_path / "copy.xlsx"
    original = Path(xlsx_path)
    before = original.read_bytes()
    save_workbook_as(session_id, str(copy))
    saved = copy.read_bytes()
    undo_change(session_id)
    assert copy.read_bytes() == saved
    redo_change(session_id)
    assert original.read_bytes() == before
    original.write_bytes(b"outside edit")
    with pytest.raises(ExcelMCPError, match="outside this session"):
        undo_change(session_id)
    assert original.read_bytes() == b"outside edit"
    assert copy.read_bytes() == saved


def test_last_comment_removal(session_id, xlsx_path):
    from zipfile import ZipFile
    from excel_mcp.tools.annotations import add_comment, delete_comment
    add_comment(session_id, "A1", "test")
    delete_comment(session_id, "A1")
    save_workbook(session_id)
    with ZipFile(xlsx_path) as archive:
        assert b"legacyDrawing" not in archive.read("xl/worksheets/sheet1.xml")


@pytest.fixture(autouse=True)
def clear_history():
    history.undo.clear()
    history.redo.clear()
    yield
    history.undo.clear()
    history.redo.clear()


def test_edit_undo_redo(session_id):
    original = read_cell(session_id, "Data!B2")["value"]
    write_cell(session_id, "Data!B2", 99)
    assert read_cell(session_id, "Data!B2")["value"] == 99
    undo_change(session_id)
    assert read_cell(session_id, "Data!B2")["value"] == original
    redo_change(session_id)
    assert read_cell(session_id, "Data!B2")["value"] == 99


def test_save_undo_restores_file(session_id, xlsx_path):
    before = Path(xlsx_path).read_bytes()
    write_cell(session_id, "Data!B2", 99)
    save_workbook(session_id)
    undo_change(session_id)
    assert Path(xlsx_path).read_bytes() == before


def test_undo_stops_on_external_disk_change(session_id, xlsx_path):
    write_cell(session_id, "Data!B2", 99)
    Path(xlsx_path).write_bytes(b"external change")
    with pytest.raises(ExcelMCPError, match="outside this session"):
        undo_change(session_id)
    assert Path(xlsx_path).read_bytes() == b"external change"
