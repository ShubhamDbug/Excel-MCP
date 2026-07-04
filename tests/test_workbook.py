import pytest
from openpyxl import load_workbook

from excel_mcp.errors import (
    InvalidPathError,
    SessionNotFoundError,
    UnsavedChangesError,
)
from excel_mcp.tools.workbook import (
    close_workbook,
    create_workbook,
    get_workbook_info,
    list_open_workbooks,
    open_workbook,
    save_workbook,
    save_workbook_as,
)


def test_open_returns_session_info(xlsx_path):
    info = open_workbook(xlsx_path)
    assert info["sheets"] == ["Data", "Empty"]
    assert info["active_sheet"] == "Data"
    assert info["unsaved_changes"] is False
    assert len(info["session_id"]) == 8


def test_open_missing_file(tmp_path):
    with pytest.raises(InvalidPathError, match="not found"):
        open_workbook(str(tmp_path / "nope.xlsx"))


def test_open_rejects_relative_path():
    with pytest.raises(InvalidPathError, match="absolute"):
        open_workbook("book.xlsx")


def test_open_rejects_wrong_extension(tmp_path):
    p = tmp_path / "data.csv"
    p.write_text("a,b\n1,2\n")
    with pytest.raises(InvalidPathError, match="Unsupported"):
        open_workbook(str(p))


def test_create_and_save(tmp_path):
    path = tmp_path / "new.xlsx"
    info = create_workbook(str(path))
    assert info["unsaved_changes"] is True
    assert not path.exists()
    save_workbook(info["session_id"])
    assert path.exists()


def test_create_existing_requires_overwrite(xlsx_path):
    with pytest.raises(InvalidPathError, match="already exists"):
        create_workbook(xlsx_path)
    info = create_workbook(xlsx_path, overwrite=True)
    assert info["session_id"]


def test_save_as_retargets_session(session_id, tmp_path):
    new_path = tmp_path / "copy.xlsx"
    result = save_workbook_as(session_id, str(new_path))
    assert result["path"] == str(new_path)
    assert load_workbook(new_path).sheetnames == ["Data", "Empty"]


def test_close_refuses_dirty(tmp_path):
    info = create_workbook(str(tmp_path / "x.xlsx"))
    with pytest.raises(UnsavedChangesError):
        close_workbook(info["session_id"])
    close_workbook(info["session_id"], discard_changes=True)
    assert list_open_workbooks() == []


def test_unknown_session_error_lists_open(session_id):
    with pytest.raises(SessionNotFoundError, match=session_id):
        save_workbook("bogus123")


def test_workbook_info_details(session_id):
    info = get_workbook_info(session_id)
    data_sheet = next(d for d in info["sheet_details"] if d["name"] == "Data")
    assert data_sheet["rows"] == 4
    assert data_sheet["columns"] == 3
