import json
import sys

import pytest
from PIL import Image as PILImage

from excel_mcp.errors import ExcelMCPError, InvalidPathError
from excel_mcp.session import manager
from excel_mcp.tools.annotations import (
    add_comment,
    delete_comment,
    get_comments,
    remove_hyperlink,
    set_hyperlink,
)
from excel_mcp.tools.data import read_range
from excel_mcp.tools.images import delete_image, insert_image, list_images
from excel_mcp.tools.live import export_pdf, run_macro
from excel_mcp.tools.protection import protect_sheet, set_cell_locked, unprotect_sheet
from excel_mcp.tools.transfer import export_csv, export_json, import_csv


def ws(session_id, name="Data"):
    return manager.get(session_id).workbook[name]


# --- comments -----------------------------------------------------------

def test_comment_roundtrip(session_id):
    add_comment(session_id, "Data!B2", "Verify this age", author="Reviewer")
    result = get_comments(session_id, sheet="Data")
    assert result["count"] == 1
    assert result["comments"][0] == {
        "cell": "B2", "text": "Verify this age", "author": "Reviewer",
    }
    delete_comment(session_id, "Data!B2")
    assert get_comments(session_id, sheet="Data")["count"] == 0


def test_delete_missing_comment(session_id):
    add_comment(session_id, "A1", "here")
    with pytest.raises(ExcelMCPError, match="Cells with comments: A1"):
        delete_comment(session_id, "C3")


def test_empty_comment_rejected(session_id):
    with pytest.raises(ExcelMCPError, match="empty"):
        add_comment(session_id, "A1", "   ")


# --- hyperlinks -----------------------------------------------------------

def test_external_hyperlink(session_id):
    set_hyperlink(session_id, "Data!E1", "https://anthropic.com", display="Docs")
    c = ws(session_id)["E1"]
    assert c.hyperlink.target == "https://anthropic.com"
    assert c.value == "Docs"
    assert c.font.underline == "single"


def test_hyperlink_defaults_display_to_url(session_id):
    set_hyperlink(session_id, "E2", "https://example.com")
    assert ws(session_id)["E2"].value == "https://example.com"


def test_hyperlink_keeps_existing_value(session_id):
    set_hyperlink(session_id, "Data!A2", "https://example.com")
    assert ws(session_id)["A2"].value == "Ana"


def test_internal_hyperlink(session_id):
    set_hyperlink(session_id, "E3", "#Empty!A1", display="go to Empty")
    link = ws(session_id)["E3"].hyperlink
    assert link.location == "Empty!A1" and link.target is None


def test_remove_hyperlink(session_id):
    set_hyperlink(session_id, "E1", "https://example.com")
    remove_hyperlink(session_id, "E1")
    assert ws(session_id)["E1"].hyperlink is None
    with pytest.raises(ExcelMCPError, match="no hyperlink"):
        remove_hyperlink(session_id, "E1")


# --- CSV / JSON transfer ---------------------------------------------------

def test_import_csv_with_types(session_id, tmp_path):
    src = tmp_path / "in.csv"
    src.write_text("Item,Qty,Price\nNails,100,2.5\nGlue,,1\n", encoding="utf-8")
    result = import_csv(session_id, str(src), start_cell="A1", sheet="Empty")
    assert result["imported_rows"] == 3 and result["columns"] == 3
    values = read_range(session_id, "Empty!A1:C3")["values"]
    assert values[1] == ["Nails", 100, 2.5]  # typed, not strings
    assert values[2] == ["Glue", None, 1]


def test_import_csv_as_text(session_id, tmp_path):
    src = tmp_path / "in.csv"
    src.write_text("a,1\n", encoding="utf-8")
    import_csv(session_id, str(src), start_cell="A1", sheet="Empty", detect_types=False)
    assert read_range(session_id, "Empty!B1")["values"] == [["1"]]


def test_export_csv_roundtrip(session_id, tmp_path):
    out = tmp_path / "out.csv"
    result = export_csv(session_id, str(out), sheet="Data")
    assert result["rows"] == 4
    lines = out.read_text(encoding="utf-8").strip().splitlines()
    assert lines[0] == "Name,Age,City"
    assert lines[1] == "Ana,31,Lisbon"


def test_export_refuses_overwrite(session_id, tmp_path):
    out = tmp_path / "out.csv"
    out.write_text("precious data", encoding="utf-8")
    with pytest.raises(InvalidPathError, match="already exists"):
        export_csv(session_id, str(out), sheet="Data")
    export_csv(session_id, str(out), sheet="Data", overwrite=True)
    assert "Name" in out.read_text(encoding="utf-8")


def test_export_json_records(session_id, tmp_path):
    out = tmp_path / "out.json"
    result = export_json(session_id, str(out), sheet="Data")
    assert result["records"] == 3
    records = json.loads(out.read_text(encoding="utf-8"))
    assert records[0] == {"Name": "Ana", "Age": 31, "City": "Lisbon"}


def test_export_json_arrays(session_id, tmp_path):
    out = tmp_path / "out.json"
    export_json(session_id, str(out), range="Data!A1:B2", first_row_is_header=False)
    assert json.loads(out.read_text(encoding="utf-8")) == [["Name", "Age"], ["Ana", 31]]


# --- images -----------------------------------------------------------------

@pytest.fixture
def png_path(tmp_path):
    path = tmp_path / "logo.png"
    PILImage.new("RGB", (40, 20), "red").save(path)
    return str(path)


def test_insert_and_list_image(session_id, png_path):
    result = insert_image(session_id, png_path, "Data!E5")
    assert result == {
        "image_index": 0, "anchor": "Data!E5", "width_px": 40, "height_px": 20,
    }
    listing = list_images(session_id, sheet="Data")
    assert listing["count"] == 1 and listing["images"][0]["anchor"] == "E5"


def test_insert_image_proportional_scale(session_id, png_path):
    result = insert_image(session_id, png_path, "E5", width_px=80)
    assert result["width_px"] == 80 and result["height_px"] == 40


def test_delete_image(session_id, png_path):
    insert_image(session_id, png_path, "E5")
    delete_image(session_id, 0, sheet="Data")
    assert list_images(session_id, sheet="Data")["count"] == 0
    with pytest.raises(ExcelMCPError, match="no images"):
        delete_image(session_id, 0, sheet="Data")


def test_insert_image_bad_type(session_id, tmp_path):
    bad = tmp_path / "not_an_image.docx"
    bad.write_text("nope")
    with pytest.raises(InvalidPathError, match="Unsupported file type"):
        insert_image(session_id, str(bad), "A1")


# --- protection -------------------------------------------------------------

def test_protect_sheet_defaults(session_id):
    result = protect_sheet(session_id, sheet="Data", password="pw")
    assert result["protected"] and result["password_set"]
    p = ws(session_id).protection
    assert p.sheet is True
    assert p.selectLockedCells is False  # selecting stays allowed
    assert p.formatCells is True         # formatting stays blocked
    assert bool(p.password)


def test_protect_sheet_allows(session_id):
    protect_sheet(session_id, sheet="Data", allow_formatting=True, allow_sorting=True)
    p = ws(session_id).protection
    assert p.formatCells is False and p.sort is False and p.autoFilter is True


def test_unprotect_sheet(session_id):
    protect_sheet(session_id, sheet="Data")
    unprotect_sheet(session_id, sheet="Data")
    assert ws(session_id).protection.sheet is False


def test_set_cell_locked(session_id):
    set_cell_locked(session_id, "Data!B2:B4", locked=False)
    assert ws(session_id)["B2"].protection.locked is False
    assert ws(session_id)["A2"].protection.locked is True  # untouched default


# --- live Excel ---------------------------------------------------------------

def _excel_available() -> bool:
    if sys.platform != "win32":
        return False
    try:
        import winreg

        winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, "Excel.Application")
        import win32com.client  # noqa: F401
        return True
    except (OSError, ImportError):
        return False


requires_excel = pytest.mark.skipif(
    not _excel_available(), reason="needs desktop Excel + pywin32 on Windows"
)


def test_run_macro_requires_xlsm(session_id):
    with pytest.raises(ExcelMCPError, match=r"\.xlsm"):
        run_macro(session_id, "DoStuff")


@requires_excel
def test_export_pdf(session_id, tmp_path):
    out = tmp_path / "report.pdf"
    result = export_pdf(session_id, str(out), sheet="Data")
    assert result["scope"] == "Data"
    assert out.read_bytes()[:5] == b"%PDF-"
