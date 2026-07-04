import pytest

from excel_mcp.errors import ExcelMCPError, SheetNotFoundError
from excel_mcp.session import manager
from excel_mcp.tools.sheets import (
    add_sheet,
    copy_sheet,
    delete_sheet,
    list_sheets,
    rename_sheet,
    set_active_sheet,
)


def test_list_sheets(session_id):
    sheets = list_sheets(session_id)
    assert [s["name"] for s in sheets] == ["Data", "Empty"]
    assert sheets[0]["is_active"] is True


def test_add_sheet_at_index(session_id):
    result = add_sheet(session_id, "First", index=0)
    assert result["sheets"] == ["First", "Data", "Empty"]
    assert manager.get(session_id).dirty is True


def test_add_duplicate_rejected(session_id):
    with pytest.raises(ExcelMCPError, match="already exists"):
        add_sheet(session_id, "Data")


def test_delete_sheet(session_id):
    result = delete_sheet(session_id, "Empty")
    assert result["sheets"] == ["Data"]


def test_delete_unknown_sheet(session_id):
    with pytest.raises(SheetNotFoundError, match="Available sheets: Data, Empty"):
        delete_sheet(session_id, "Nope")


def test_cannot_delete_last_sheet(session_id):
    delete_sheet(session_id, "Empty")
    with pytest.raises(ExcelMCPError, match="only sheet"):
        delete_sheet(session_id, "Data")


def test_rename_sheet(session_id):
    result = rename_sheet(session_id, "Empty", "Notes")
    assert result["sheets"] == ["Data", "Notes"]


def test_copy_sheet_keeps_values(session_id):
    result = copy_sheet(session_id, "Data", new_name="Backup")
    assert result["copied"]["to"] == "Backup"
    wb = manager.get(session_id).workbook
    assert wb["Backup"]["A2"].value == "Ana"


def test_set_active_sheet(session_id):
    set_active_sheet(session_id, "Empty")
    assert manager.get(session_id).workbook.active.title == "Empty"
