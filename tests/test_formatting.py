import pytest
from openpyxl import load_workbook

from excel_mcp.errors import ExcelMCPError
from excel_mcp.session import manager
from excel_mcp.tools.formatting import (
    apply_conditional_formatting,
    apply_style_preset,
    auto_fit_columns,
    format_as_table,
    freeze_panes,
    get_cell_format,
    merge_cells,
    set_alignment,
    set_borders,
    set_column_width,
    set_fill_color,
    set_font,
    set_number_format,
    set_row_height,
    unmerge_cells,
)


def ws(session_id, name="Data"):
    return manager.get(session_id).workbook[name]


def test_set_font_partial_update(session_id):
    set_font(session_id, "Data!A1:C1", bold=True, color="white")
    set_font(session_id, "Data!A1", size=14)
    a1 = ws(session_id)["A1"]
    assert a1.font.bold is True          # preserved by the second call
    assert a1.font.size == 14
    assert a1.font.color.rgb == "FFFFFFFF"
    assert manager.get(session_id).dirty is True


def test_set_font_hex_color(session_id):
    set_font(session_id, "A1", color="#FF0000")
    assert ws(session_id)["A1"].font.color.rgb == "FFFF0000"


def test_invalid_color_rejected(session_id):
    with pytest.raises(ExcelMCPError, match="Invalid color"):
        set_font(session_id, "A1", color="not-a-color")


def test_set_fill_color_and_clear(session_id):
    set_fill_color(session_id, "A1:C1", "light_blue")
    assert ws(session_id)["B1"].fill.start_color.rgb == "FFDDEBF7"
    set_fill_color(session_id, "A1:C1", "none")
    assert ws(session_id)["B1"].fill.fill_type is None


def test_set_borders_all(session_id):
    set_borders(session_id, "Data!A1:C2", style="medium")
    b2 = ws(session_id)["B2"].border
    assert b2.top.style == b2.bottom.style == b2.left.style == b2.right.style == "medium"


def test_set_borders_outline_only(session_id):
    set_borders(session_id, "Data!A1:C3", style="thick", edges=["outline"])
    center = ws(session_id)["B2"].border
    assert center.top.style is None and center.left.style is None
    corner = ws(session_id)["A1"].border
    assert corner.top.style == "thick" and corner.left.style == "thick"
    assert corner.bottom.style is None  # interior edge
    bottom_mid = ws(session_id)["B3"].border
    assert bottom_mid.bottom.style == "thick" and bottom_mid.top.style is None


def test_set_borders_invalid_style(session_id):
    with pytest.raises(ExcelMCPError, match="Invalid border style"):
        set_borders(session_id, "A1", style="wavy")


def test_set_alignment(session_id):
    set_alignment(session_id, "A1:C1", horizontal="center", wrap_text=True)
    a1 = ws(session_id)["A1"].alignment
    assert a1.horizontal == "center" and a1.wrap_text is True


def test_number_format_alias_and_custom(session_id):
    set_number_format(session_id, "B2:B4", "currency")
    assert ws(session_id)["B2"].number_format == "$#,##0.00"
    set_number_format(session_id, "B2", "0.000")
    assert ws(session_id)["B2"].number_format == "0.000"


def test_column_width_span(session_id):
    set_column_width(session_id, "A:C", 22, sheet="Data")
    dims = ws(session_id).column_dimensions
    assert dims["A"].width == 22 and dims["C"].width == 22


def test_row_height(session_id):
    set_row_height(session_id, "1", 30, sheet="Data")
    assert ws(session_id).row_dimensions[1].height == 30


def test_invalid_column_spec(session_id):
    with pytest.raises(ExcelMCPError, match="Invalid columns"):
        set_column_width(session_id, "1:3", 10, sheet="Data")


def test_auto_fit_columns(session_id):
    result = auto_fit_columns(session_id, sheet="Data")
    # 'Lisbon' (6 chars) + 2 padding, clamped to a minimum of 8
    assert result["widths"]["C"] == 8
    assert ws(session_id).column_dimensions["C"].width == 8


def test_merge_and_unmerge(session_id):
    merge_cells(session_id, "Data!A6:C6")
    assert "A6:C6" in [str(m) for m in ws(session_id).merged_cells.ranges]
    unmerge_cells(session_id, "Data!A6:C6")
    assert len(ws(session_id).merged_cells.ranges) == 0


def test_unmerge_requires_merged_range(session_id):
    with pytest.raises(ExcelMCPError, match="not a merged range"):
        unmerge_cells(session_id, "A1:B1")


def test_merge_single_cell_rejected(session_id):
    with pytest.raises(ExcelMCPError, match="single cell"):
        merge_cells(session_id, "A1")


def test_freeze_and_unfreeze(session_id):
    freeze_panes(session_id, "Data!B2")
    assert ws(session_id).freeze_panes == "B2"
    freeze_panes(session_id, sheet="Data")
    assert ws(session_id).freeze_panes is None


def test_format_as_table_autoname(session_id):
    result = format_as_table(session_id, "Data!A1:C4")
    assert result["table"] == "Table1"
    assert "Table1" in ws(session_id).tables


def test_table_duplicate_name_rejected(session_id):
    format_as_table(session_id, "Data!A1:C4", table_name="Sales")
    with pytest.raises(ExcelMCPError, match="already exists"):
        format_as_table(session_id, "Data!A1:C3", table_name="Sales")


def test_table_invalid_name_rejected(session_id):
    with pytest.raises(ExcelMCPError, match="Invalid table name"):
        format_as_table(session_id, "Data!A1:C4", table_name="my table")


def test_table_needs_data_row(session_id):
    with pytest.raises(ExcelMCPError, match="header row plus"):
        format_as_table(session_id, "Data!A1:C1")


def test_conditional_color_scale(session_id):
    apply_conditional_formatting(session_id, "Data!B2:B4", "color_scale")
    assert len(ws(session_id).conditional_formatting) == 1


def test_conditional_cell_value(session_id):
    apply_conditional_formatting(
        session_id, "Data!B2:B4", "cell_value",
        operator="greaterThan", values=[30], fill_color="light_red",
    )
    assert len(ws(session_id).conditional_formatting) == 1


def test_conditional_between_needs_two_values(session_id):
    with pytest.raises(ExcelMCPError, match="exactly 2"):
        apply_conditional_formatting(
            session_id, "B2:B4", "cell_value", operator="between", values=[1],
        )


def test_conditional_unknown_type(session_id):
    with pytest.raises(ExcelMCPError, match="Unknown rule_type"):
        apply_conditional_formatting(session_id, "B2:B4", "rainbow")


def test_preset_header(session_id):
    apply_style_preset(session_id, "Data!A1:C1", "header")
    a1 = ws(session_id)["A1"]
    assert a1.font.bold is True
    assert a1.fill.start_color.rgb == "FF1F4E79"
    assert a1.alignment.horizontal == "center"


def test_preset_zebra_skips_first_row(session_id):
    apply_style_preset(session_id, "Data!A1:C4", "zebra")
    assert ws(session_id)["A1"].fill.fill_type is None
    assert ws(session_id)["A2"].fill.start_color.rgb == "FFD9D9D9"
    assert ws(session_id)["A3"].fill.fill_type is None


def test_preset_total_row(session_id):
    apply_style_preset(session_id, "Data!A4:C4", "total_row")
    a4 = ws(session_id)["A4"]
    assert a4.font.bold is True and a4.border.top.style == "double"


def test_preset_unknown(session_id):
    with pytest.raises(ExcelMCPError, match="Unknown preset"):
        apply_style_preset(session_id, "A1", "sparkles")


def test_get_cell_format(session_id):
    set_font(session_id, "A1", bold=True, color="red")
    set_fill_color(session_id, "A1", "yellow")
    set_number_format(session_id, "A1", "percent")
    info = get_cell_format(session_id, "Data!A1")
    assert info["font"]["bold"] is True
    assert info["font"]["color"] == "FFFF0000"
    assert info["fill_color"] == "FFFFFF00"
    assert info["number_format"] == "0.0%"


def cf_rules(session_id):
    return [r for cf in ws(session_id).conditional_formatting for r in cf.rules]


def test_whole_grid_range_rejected_fast(session_id):
    with pytest.raises(ExcelMCPError, match="cell limit"):
        set_fill_color(session_id, "A1:XFD1048576", "yellow")


def test_freeze_panes_honors_sheet_param(session_id):
    freeze_panes(session_id, "B2", sheet="Empty")
    assert manager.get(session_id).workbook["Empty"].freeze_panes == "B2"
    assert ws(session_id).freeze_panes is None  # active sheet untouched


def test_set_alignment_invalid_values_rejected(session_id):
    with pytest.raises(ExcelMCPError, match="Invalid horizontal"):
        set_alignment(session_id, "A1", horizontal="centre")
    with pytest.raises(ExcelMCPError, match="Invalid vertical"):
        set_alignment(session_id, "A1", vertical="middle")
    with pytest.raises(ExcelMCPError, match="text_rotation"):
        set_alignment(session_id, "A1", text_rotation=270)


def test_row_and_column_specs_bounded(session_id):
    with pytest.raises(ExcelMCPError, match="Invalid rows"):
        set_row_height(session_id, "5:0", 20, sheet="Data")
    with pytest.raises(ExcelMCPError, match="Invalid rows"):
        set_row_height(session_id, "2000000", 20, sheet="Data")
    with pytest.raises(ExcelMCPError, match="beyond Excel's last column"):
        set_column_width(session_id, "ZZZ", 10, sheet="Data")


def test_merge_overlap_rejected(session_id):
    merge_cells(session_id, "Data!A6:C6")
    with pytest.raises(ExcelMCPError, match="overlaps"):
        merge_cells(session_id, "Data!B6:D7")


def test_table_name_case_insensitive_duplicate(session_id):
    format_as_table(session_id, "Data!A1:C4", table_name="Sales")
    with pytest.raises(ExcelMCPError, match="already exists"):
        format_as_table(session_id, "Data!E1:F2", table_name="SALES")


def test_table_cell_like_name_rejected(session_id):
    with pytest.raises(ExcelMCPError, match="cell references"):
        format_as_table(session_id, "Data!A1:C4", table_name="C4")
    with pytest.raises(ExcelMCPError, match="cell references"):
        format_as_table(session_id, "Data!A1:C4", table_name="r")


def test_table_empty_header_rejected(session_id):
    ws(session_id)["B1"] = None
    with pytest.raises(ExcelMCPError, match="empty cell"):
        format_as_table(session_id, "Data!A1:C4")


def test_table_duplicate_header_rejected(session_id):
    ws(session_id)["C1"] = "name"  # duplicates 'Name' ignoring case
    with pytest.raises(ExcelMCPError, match="must be unique"):
        format_as_table(session_id, "Data!A1:C4")


def test_table_overlap_rejected(session_id):
    format_as_table(session_id, "Data!A1:C4", table_name="T_one")
    with pytest.raises(ExcelMCPError, match="overlaps"):
        format_as_table(session_id, "Data!A2:C4", table_name="T_two")


def test_cf_cell_value_operand_coercion(session_id):
    apply_conditional_formatting(
        session_id, "Data!B2:B4", "cell_value", operator="equal", values=[True],
    )
    apply_conditional_formatting(
        session_id, "Data!B2:B4", "cell_value", operator="greaterThan", values=["30"],
    )
    apply_conditional_formatting(
        session_id, "Data!A2:A4", "cell_value", operator="equal", values=['say "hi"'],
    )
    formulas = [list(r.formula) for r in cf_rules(session_id)]
    assert ["TRUE"] in formulas          # bool, not the invalid token True
    assert ["30"] in formulas            # numeric string compared as number
    assert ['"say ""hi"""'] in formulas  # text quoted, inner quotes doubled


def test_data_bar_single_color_enforced(session_id):
    with pytest.raises(ExcelMCPError, match="single color"):
        apply_conditional_formatting(
            session_id, "B2:B4", "data_bar", colors=["red", "blue"],
        )


def test_get_cell_format_merged_reports_anchor_style(session_id):
    set_font(session_id, "Data!A6", bold=True)
    merge_cells(session_id, "Data!A6:C6")
    info = get_cell_format(session_id, "Data!B6")
    assert info["merged_range"] == "A6:C6"
    assert info["font"]["bold"] is True


def test_get_cell_format_does_not_create_dimensions(session_id):
    info = get_cell_format(session_id, "Data!E5")
    assert info["column_width"] is None and info["row_height"] is None
    assert "E" not in ws(session_id).column_dimensions
    assert 5 not in ws(session_id).row_dimensions


def test_formatting_survives_save(session_id, tmp_path):
    set_fill_color(session_id, "Data!A1:C1", "dark_blue")
    set_font(session_id, "Data!A1:C1", bold=True, color="white")
    format_as_table(session_id, "Data!A1:C4", table_name="People")
    freeze_panes(session_id, "Data!A2")
    out = tmp_path / "styled.xlsx"
    manager.save(manager.get(session_id).session_id, str(out))

    wb = load_workbook(out)
    sheet = wb["Data"]
    assert sheet["A1"].font.bold is True
    assert sheet["A1"].fill.start_color.rgb == "FF1F4E79"
    assert "People" in sheet.tables
    assert sheet.freeze_panes == "A2"
