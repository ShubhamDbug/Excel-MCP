# Excel-MCP-Next QA

## Retest after fixes

All 84 tools returned success on valid inputs across the full MCP run and VBA test. The full run deliberately checks rejection of VBA on xlsx. The disposable xlsm function returned 42 for input 41. PDF export took 3.536 seconds on this sample. The edited workbook opened in Excel. Live readback confirmed both undo and redo on a number and a formula.

Save As undo now checks both paths and switches sessions without deleting either file. The conflict reproduction preserved both the independent edit and the copy. Undo of the very first save also keeps the saved file.

All 161 pytest cases passed. Windows still reported COM disconnect 0x80010108 during Excel cleanup under pytest. The final MCP run did not log this diagnostic. These are scenario checks, not a guarantee for every workbook.

## Original results before fixes

**Hold release.** All 84 tools were called over MCP on Windows with disposable files. 79 returned success on their first recorded scenario, including one that failed a later data safety test. Two calls failed directly, two lacked prerequisites after those failures, and one deliberately tested invalid input. An OK response alone does not verify every saved workbook feature.

## Findings

1. **Critical — data loss.** Create and save A, Save As B, edit and save A independently, then undo in the first session. The server reported success, erased the independent edit in A and removed B. See [reproduction](../scripts/qa_revert.py) and results. Check both paths before mutation and preserve both files on conflict. Review redo too because the same path deletion logic runs in both directions.
2. **High — live undo.** Writing 12 and =J1*2 to J1:K1 produced 12 and 24. Excel returned "12" through Formula. Comparing it with the original integer blocked undo and left redo empty. Store Excel's own post-write representation. Text-only undo and redo passed with readback.
3. **High — opening an edited workbook.** Excel rejected copy.xlsx with COM error -2146827284 after formatting, chart and image operations and Save As. Live connect therefore had no open target. Both succeeded on a simple workbook. Cause unresolved.
4. **Performance.** PDF export produced an 86,884-byte file but occupied roughly 63 seconds. Clients with shorter deadlines may time out.
5. **Coverage gap.** The server correctly rejected a macro call on an xlsx. No trusted macro fixture was provided, so successful VBA execution remains unverified.

## Evidence

Main run · Live numeric run · Live text run · [Test client](../scripts/qa_mcp.py)

An initial client setup run failed to parse the session ID from JSON text. Its dependent requests lacked valid IDs and were excluded. The table records the first response for each tool after correcting the client. File undo and redo returned 5 → 2 → 5. Formula recalculation returned 2, 10 and 16. Sorting, deduplication and selected formatting were checked through readback.

## Tool results

| Tool | First response | Assessment |
|---|---|---|
| add_chart | OK | MCP smoke check |
| add_comment | OK | MCP smoke check |
| add_data_validation | OK | MCP smoke check |
| add_sheet | OK | MCP smoke check |
| append_rows | OK | MCP smoke check |
| apply_conditional_formatting | OK | MCP smoke check |
| apply_style_preset | OK | MCP smoke check |
| auto_fit_columns | OK | MCP smoke check |
| clear_range | OK | MCP smoke check |
| close_workbook | OK | MCP smoke check |
| copy_sheet | OK | MCP smoke check |
| create_workbook | OK | MCP smoke check |
| define_named_range | OK | MCP smoke check |
| delete_chart | OK | MCP smoke check |
| delete_columns | OK | MCP smoke check |
| delete_comment | OK | MCP smoke check |
| delete_image | OK | MCP smoke check |
| delete_named_range | OK | MCP smoke check |
| delete_rows | OK | MCP smoke check |
| delete_sheet | OK | MCP smoke check |
| export_csv | OK | MCP smoke check |
| export_json | OK | MCP smoke check |
| export_pdf | OK | PDF produced. About 63 seconds elapsed. |
| fill_formula | OK | MCP smoke check |
| find_in_workbook | OK | MCP smoke check |
| format_as_table | OK | MCP smoke check |
| freeze_panes | OK | MCP smoke check |
| get_cell_format | OK | MCP smoke check |
| get_comments | OK | MCP smoke check |
| get_formula | OK | MCP smoke check |
| get_used_range | OK | MCP smoke check |
| get_workbook_info | OK | MCP smoke check |
| history_status | OK | MCP smoke check |
| import_csv | OK | MCP smoke check |
| insert_columns | OK | MCP smoke check |
| insert_image | OK | MCP smoke check |
| insert_rows | OK | MCP smoke check |
| list_charts | OK | MCP smoke check |
| list_images | OK | MCP smoke check |
| list_named_ranges | OK | MCP smoke check |
| list_open_workbooks | OK | MCP smoke check |
| list_sheets | OK | MCP smoke check |
| live_connect | Error | Blocked by open failure. Passed on simple workbook. |
| live_disconnect | OK | MCP smoke check |
| live_read_range | OK | MCP smoke check |
| live_redo | Error | Blocked by undo failure. Text passed. |
| live_status | OK | MCP smoke check |
| live_undo | Error | False conflict on numeric and formula range. Text passed. |
| live_write_range | OK | MCP smoke check |
| merge_cells | OK | MCP smoke check |
| open_in_excel | Error | Failed on edited copy. Passed on simple workbook. |
| open_workbook | OK | MCP smoke check |
| protect_sheet | OK | MCP smoke check |
| read_calculated_range | OK | MCP smoke check |
| read_cell | OK | MCP smoke check |
| read_range | OK | MCP smoke check |
| read_sheet | OK | MCP smoke check |
| recalculate_workbook | OK | MCP smoke check |
| redo_change | OK | MCP smoke check |
| remove_duplicates | OK | MCP smoke check |
| remove_hyperlink | OK | MCP smoke check |
| rename_sheet | OK | MCP smoke check |
| replace_in_range | OK | MCP smoke check |
| run_macro | Error | Expected rejection on xlsx. VBA execution unverified. |
| save_workbook | OK | MCP smoke check |
| save_workbook_as | OK | Copy created. See undo conflict. |
| set_active_sheet | OK | MCP smoke check |
| set_alignment | OK | MCP smoke check |
| set_auto_filter | OK | MCP smoke check |
| set_borders | OK | MCP smoke check |
| set_cell_locked | OK | MCP smoke check |
| set_column_width | OK | MCP smoke check |
| set_fill_color | OK | MCP smoke check |
| set_font | OK | MCP smoke check |
| set_formula | OK | MCP smoke check |
| set_hyperlink | OK | MCP smoke check |
| set_number_format | OK | MCP smoke check |
| set_row_height | OK | MCP smoke check |
| sort_range | OK | MCP smoke check |
| undo_change | OK | Basic undo passed. Critical data loss after Save As in conflict test. |
| unmerge_cells | OK | MCP smoke check |
| unprotect_sheet | OK | MCP smoke check |
| write_cell | OK | MCP smoke check |
| write_range | OK | MCP smoke check |
