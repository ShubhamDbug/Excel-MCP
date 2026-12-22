"""Profiles apply to discovery and execution, including direct calls by name."""
import os

READS = frozenset("""
read_cell read_range read_sheet read_calculated_range get_workbook_info list_open_workbooks
list_sheets get_used_range find_in_workbook get_cell_format get_formula list_named_ranges
list_charts get_comments list_images history_status live_read_range live_status
""".split())
INSPECT = (READS - {"live_read_range","live_status"}) | {"open_workbook","close_workbook"}
BASIC = INSPECT | set("""
create_workbook save_workbook save_workbook_as write_cell write_range append_rows
clear_range add_sheet set_active_sheet set_formula fill_formula apply_style_preset
set_number_format auto_fit_columns freeze_panes undo_change redo_change
""".split())
PROFILES = {
    "readonly": INSPECT,
    "essential": BASIC,
    "analysis": BASIC | set("""
        add_chart delete_chart sort_range set_auto_filter remove_duplicates
        add_data_validation apply_conditional_formatting format_as_table
        recalculate_workbook define_named_range delete_named_range export_csv export_json
    """.split()),
    "live": set("live_connect live_disconnect live_status live_read_range live_write_range live_undo live_redo".split()),
    "full": None,
}

def profile():
    key = os.getenv("EXCEL_MCP_PROFILE", "full").lower()
    if key not in PROFILES:
        raise ValueError("Unknown EXCEL_MCP_PROFILE. Choose " + ", ".join(PROFILES))
    return key

def enabled(name):
    allowed = PROFILES[profile()]
    return allowed is None or name in allowed
