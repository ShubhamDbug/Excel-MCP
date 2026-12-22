# Excel Next tool reference

Use the short names below with MCP tools/call. In Codex the prefix is mcp__excel_next__. Replace the example folder C:/QA with an existing folder. Replace <session_id> and <connection_id> with the returned IDs. Examples are independent and assume the named sheets, objects and inputs exist. Output keys show one successful response and can vary with options. Clients may return JSON in text content. Check isError before parsing.

## File workflow

Call create_workbook with an unused path or open_workbook with an existing file. Use the returned session_id for edits. Call save_workbook and then close_workbook. Omitted sheet names normally select the active sheet. Use list_sheets to check names. Use read_range with next_range to continue truncated reads. Recalculate before reading cached formula results.

## Live workflow

Open the file in Windows desktop Excel. If using open_in_excel, close the file session afterward. Call live_connect with the same absolute path. Pass connection_id, sheet and an unqualified range to live_read_range or live_write_range. Use live_undo and live_redo before disconnecting. Save in Excel. live_disconnect clears history and leaves Excel open.

## Recovery

For an invalid session use list_open_workbooks. After a restart reopen the saved file. For conflicting changes inspect both versions before proceeding. For range errors check sheet names, dimensions and the starting cell. File and live histories each retain up to 20 changes. Undo cannot reverse external macro effects or remove exported files. Undo of Save As keeps both files. Avoid simultaneous live and file editing of one path.

## Index

- [add_chart](#add_chart)
- [add_comment](#add_comment)
- [add_data_validation](#add_data_validation)
- [add_sheet](#add_sheet)
- [append_rows](#append_rows)
- [apply_conditional_formatting](#apply_conditional_formatting)
- [apply_style_preset](#apply_style_preset)
- [auto_fit_columns](#auto_fit_columns)
- [clear_range](#clear_range)
- [close_workbook](#close_workbook)
- [copy_sheet](#copy_sheet)
- [create_workbook](#create_workbook)
- [define_named_range](#define_named_range)
- [delete_chart](#delete_chart)
- [delete_columns](#delete_columns)
- [delete_comment](#delete_comment)
- [delete_image](#delete_image)
- [delete_named_range](#delete_named_range)
- [delete_rows](#delete_rows)
- [delete_sheet](#delete_sheet)
- [export_csv](#export_csv)
- [export_json](#export_json)
- [export_pdf](#export_pdf)
- [fill_formula](#fill_formula)
- [find_in_workbook](#find_in_workbook)
- [format_as_table](#format_as_table)
- [freeze_panes](#freeze_panes)
- [get_cell_format](#get_cell_format)
- [get_comments](#get_comments)
- [get_formula](#get_formula)
- [get_used_range](#get_used_range)
- [get_workbook_info](#get_workbook_info)
- [history_status](#history_status)
- [import_csv](#import_csv)
- [insert_columns](#insert_columns)
- [insert_image](#insert_image)
- [insert_rows](#insert_rows)
- [list_charts](#list_charts)
- [list_images](#list_images)
- [list_named_ranges](#list_named_ranges)
- [list_open_workbooks](#list_open_workbooks)
- [list_sheets](#list_sheets)
- [live_connect](#live_connect)
- [live_disconnect](#live_disconnect)
- [live_read_range](#live_read_range)
- [live_redo](#live_redo)
- [live_status](#live_status)
- [live_undo](#live_undo)
- [live_write_range](#live_write_range)
- [merge_cells](#merge_cells)
- [open_in_excel](#open_in_excel)
- [open_workbook](#open_workbook)
- [protect_sheet](#protect_sheet)
- [read_calculated_range](#read_calculated_range)
- [read_cell](#read_cell)
- [read_range](#read_range)
- [read_sheet](#read_sheet)
- [recalculate_workbook](#recalculate_workbook)
- [redo_change](#redo_change)
- [remove_duplicates](#remove_duplicates)
- [remove_hyperlink](#remove_hyperlink)
- [rename_sheet](#rename_sheet)
- [replace_in_range](#replace_in_range)
- [run_macro](#run_macro)
- [save_workbook](#save_workbook)
- [save_workbook_as](#save_workbook_as)
- [set_active_sheet](#set_active_sheet)
- [set_alignment](#set_alignment)
- [set_auto_filter](#set_auto_filter)
- [set_borders](#set_borders)
- [set_cell_locked](#set_cell_locked)
- [set_column_width](#set_column_width)
- [set_fill_color](#set_fill_color)
- [set_font](#set_font)
- [set_formula](#set_formula)
- [set_hyperlink](#set_hyperlink)
- [set_number_format](#set_number_format)
- [set_row_height](#set_row_height)
- [sort_range](#sort_range)
- [undo_change](#undo_change)
- [unmerge_cells](#unmerge_cells)
- [unprotect_sheet](#unprotect_sheet)
- [write_cell](#write_cell)
- [write_range](#write_range)

## add_chart

Embed a chart in a sheet.

chart_type: bar, bar_horizontal, line, pie, scatter, area.
data_range holds the value column(s); with data_includes_headers=true
(default) the first row provides the series names. categories_range is the
label column/row for the axis (or the slice labels for pie). For scatter,
categories_range is required and supplies the shared x-values (no header);
each data_range column becomes one y-series.

position is the cell of the chart's top-left corner (e.g. 'E2'); it
defaults to two columns right of the data. Data and chart may be on
different sheets ('Summary!E2'). width_cm/height_cm default to 15 x 7.5.

```json
{"name": "add_chart", "arguments": {"categories_range": "A2:A4", "chart_type": "bar", "data_range": "B1:B4", "position": "G1", "session_id": "<session_id>"}}
```

Example response fields include `anchor`, `chart_index`, `sheet`, `type`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `chart_type` | string | required | Chart family. bar, bar_horizontal, line, pie, scatter, area |
| `data_range` | string | required | Source rectangle with one series per column.  |
| `categories_range` | string or null | `null` | Category labels or scatter X values, excluding headers.  |
| `position` | string or null | `null` | Top-left chart anchor cell.  |
| `title` | string or null | `null` | Chart title.  |
| `x_title` | string or null | `null` | Horizontal axis title.  |
| `y_title` | string or null | `null` | Vertical axis title.  |
| `data_includes_headers` | boolean | `true` | Treat first data row as series names.  |
| `width_cm` | number or null | `null` | Chart width in centimeters.  |
| `height_cm` | number or null | `null` | Chart height in centimeters.  |

## add_comment

Attach a comment (note) to a cell. Replaces any existing comment.

```json
{"name": "add_comment", "arguments": {"cell": "A1", "session_id": "<session_id>", "text": "QA"}}
```

Example response fields include `author`, `cell`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `cell` | string | required | Single A1 cell such as B2 or Data!B2.  |
| `text` | string | required | Nonempty note text.  |
| `author` | string | `"Excel MCP"` | Name shown on the note.  |

## add_data_validation

Add a data-validation input rule to a range.

validation_type:
- 'list': in-cell dropdown; pass options=["Yes","No"] (literal values) or
  formula='=$F$1:$F$5' to source the choices from cells.
- 'whole', 'decimal', 'date', 'text_length': pass operator (between,
  notBetween, equal, notEqual, greaterThan, greaterThanOrEqual, lessThan,
  lessThanOrEqual) and values (two for between/notBetween, otherwise one).
  Dates are ISO strings like '2026-01-31'.
- 'custom': pass formula, e.g. '=ISNUMBER(A2)'.

error_message customizes the rejection dialog; prompt shows a tooltip when
the cell is selected. Rules take effect when the file is used in Excel.

```json
{"name": "add_data_validation", "arguments": {"options": ["Yes", "No"], "range": "D2:D4", "session_id": "<session_id>", "validation_type": "list"}}
```

Example response fields include `range`, `validation_type`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `range` | string | required | A1 rectangle such as B2:D8 or Data!B2:D8.  |
| `validation_type` | string | required | Input constraint. List uses options or formula, custom uses formula. custom, date, decimal, list, text_length, whole |
| `options` | array of (string) or null | `null` | Allowed dropdown labels.  |
| `operator` | string or null | `null` | Comparison operator, for example greaterThan or between.  |
| `values` | array of (string or integer or number) or null | `null` | Comparison operands. Supply two for between or notBetween and one for other comparisons.  |
| `formula` | string or null | `null` | Excel formula using A1 references.  |
| `allow_blank` | boolean | `true` | Accept empty cells.  |
| `error_message` | string or null | `null` | Message for invalid input.  |
| `prompt` | string or null | `null` | Input guidance displayed by Excel.  |

## add_sheet

Add a new empty sheet. index 0 puts it first; omit to append at the end.

```json
{"name": "add_sheet", "arguments": {"name": "Temp", "session_id": "<session_id>"}}
```

Example response fields include `created`, `sheets`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `name` | string | required | New unique worksheet name, at most 31 characters.  |
| `index` | integer or null | `null` | Zero-based tab position. Omit to append.  |

## append_rows

Append rows starting in column A after the last used worksheet row. Excel tables are not resized.

values is a list of rows. Omit sheet to use the active sheet.

```json
{"name": "append_rows", "arguments": {"session_id": "<session_id>", "values": [["Z", 8]]}}
```

Example response fields include `appended_rows`, `first_row`, `sheet`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `values` | array of (array of (string or number or boolean or null)) | required | Rows of cell values, for example [[1,"A"],[2,"B"]]. Leading = starts a formula.  |
| `sheet` | string or null | `null` | Exact worksheet name. When optional, defaults to the active sheet.  |

## apply_conditional_formatting

Add a conditional formatting rule to a range.

rule_type:
- 'color_scale': gradient by value; colors = 2 or 3 hex/named colors
  (default red-yellow-green).
- 'data_bar': in-cell bars; colors = [bar_color] (default blue).
- 'cell_value': highlight cells matching operator (greaterThan, lessThan,
  equal, notEqual, between, notBetween, greaterThanOrEqual,
  lessThanOrEqual) against values (two values for between); uses
  fill_color/font_color.
- 'formula': highlight where an Excel formula (relative to the range's
  top-left cell) is TRUE, e.g. 'ISBLANK(A2)'; uses fill_color/font_color.

```json
{"name": "apply_conditional_formatting", "arguments": {"colors": ["red", "green"], "range": "B2:B4", "rule_type": "color_scale", "session_id": "<session_id>"}}
```

Example response fields include `range`, `rule_type`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `range` | string | required | A1 rectangle such as B2:D8 or Data!B2:D8.  |
| `rule_type` | string | required | Conditional format rule. See the tool description for associated fields. color_scale, data_bar, cell_value, formula |
| `colors` | array of (string) or null | `null` | Ordered color stops or bar color.  |
| `operator` | string or null | `null` | Comparison operator, for example greaterThan or between.  |
| `values` | array of (string or integer or number) or null | `null` | Comparison operands. Supply two for between or notBetween and one for other comparisons.  |
| `formula` | string or null | `null` | Excel formula using A1 references.  |
| `fill_color` | string | `"light_red"` | Background for matching cells.  |
| `font_color` | string or null | `null` | Text color for matching cells.  |

## apply_style_preset

Apply a common style in one call.

Presets: header (bold white on dark blue, centered), title (large bold),
zebra (banded rows, first row skipped), currency, percent,
highlight (yellow fill), total_row (bold, double top border).

```json
{"name": "apply_style_preset", "arguments": {"preset": "header", "range": "A1:B1", "session_id": "<session_id>"}}
```

Example response fields include `cells`, `formatted`, `preset`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `range` | string | required | A1 rectangle such as B2:D8 or Data!B2:D8.  |
| `preset` | string | required | Named formatting preset. header, title, zebra, currency, percent, highlight, total_row |

## auto_fit_columns

Approximate Excel's auto-fit: size each column to its longest value.

columns like 'A:F'; omit to fit every used column. Widths are clamped
to the 8-80 range.

```json
{"name": "auto_fit_columns", "arguments": {"columns": "A:B", "session_id": "<session_id>"}}
```

Example response fields include `sheet`, `widths`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `columns` | string or null | `null` | Column letter or inclusive span such as B:D.  |
| `sheet` | string or null | `null` | Exact worksheet name. When optional, defaults to the active sheet.  |

## clear_range

Clear values (not formatting) from every cell in a range.

```json
{"name": "clear_range", "arguments": {"range": "D1", "session_id": "<session_id>"}}
```

Example response fields include `cells`, `cleared`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `range` | string | required | A1 rectangle such as B2:D8 or Data!B2:D8.  |

## close_workbook

Close a workbook session and free its memory.

Refuses to close if there are unsaved changes, unless discard_changes=True.

```json
{"name": "close_workbook", "arguments": {"session_id": "<session_id>"}}
```

Example response fields include `closed`, `path`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `discard_changes` | boolean | `false` | Discard unsaved file edits when closing.  |

## copy_sheet

Duplicate a sheet within the workbook, including values and formatting.

```json
{"name": "copy_sheet", "arguments": {"name": "Scratch", "new_name": "Copy", "session_id": "<session_id>"}}
```

Example response fields include `copied`, `sheets`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `name` | string | required | Existing source worksheet name.  |
| `new_name` | string or null | `null` | New unique worksheet name, at most 31 characters.  |

## create_workbook

Create a new .xlsx workbook at the given absolute path. For VBA, open an existing .xlsm.

The file is not written to disk until save_workbook. Fails if the file
already exists unless overwrite=True. Returns a session_id for editing.

```json
{"name": "create_workbook", "arguments": {"path": "C:/QA/sample.xlsx"}}
```

Example response fields include `active_sheet`, `path`, `session_id`, `sheets`, `unsaved_changes`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `path` | string | required | Absolute workbook path ending in .xlsx or .xlsm.  |
| `overwrite` | boolean | `false` | Allow replacing an existing destination.  |

## define_named_range

Create a workbook-level named range, e.g. 'SalesData' for
'Sheet1!A1:C10'. The name can then be used in formulas: '=SUM(SalesData)'.

```json
{"name": "define_named_range", "arguments": {"name": "Quantities", "range": "B2:B4", "session_id": "<session_id>"}}
```

Example response fields include `name`, `refers_to`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `name` | string | required | Workbook-level defined name, for example Quantities.  |
| `range` | string | required | A1 rectangle such as B2:D8 or Data!B2:D8.  |

## delete_chart

Delete a chart by its index (see list_charts). The data is unaffected.

```json
{"name": "delete_chart", "arguments": {"chart_index": 0, "session_id": "<session_id>"}}
```

Example response fields include `deleted_index`, `remaining`, `type`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `chart_index` | integer | required | Zero-based index from list_charts on this sheet.  |
| `sheet` | string or null | `null` | Exact worksheet name. When optional, defaults to the active sheet.  |

## delete_columns

Delete columns starting at the given column ('B' or 1-based index).

```json
{"name": "delete_columns", "arguments": {"column": "B", "session_id": "<session_id>"}}
```

Example response fields include `deleted_columns`, `from_column`, `sheet`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `column` | string or integer | required | Column letter or one-based number.  |
| `count` | integer | `1` | Number of rows or columns, at least 1.  |
| `sheet` | string or null | `null` | Exact worksheet name. When optional, defaults to the active sheet.  |

## delete_comment

Remove the comment from a cell.

```json
{"name": "delete_comment", "arguments": {"cell": "A1", "session_id": "<session_id>"}}
```

Example response fields include `deleted_from`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `cell` | string | required | Single A1 cell such as B2 or Data!B2.  |

## delete_image

Delete an embedded picture by its index (see list_images).

```json
{"name": "delete_image", "arguments": {"image_index": 0, "session_id": "<session_id>"}}
```

Example response fields include `deleted_index`, `remaining`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `image_index` | integer | required | Zero-based index from list_images on this sheet.  |
| `sheet` | string or null | `null` | Exact worksheet name. When optional, defaults to the active sheet.  |

## delete_named_range

Delete a defined name. The cells it referred to are unaffected.

```json
{"name": "delete_named_range", "arguments": {"name": "Quantities", "session_id": "<session_id>"}}
```

Example response fields include `deleted`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `name` | string | required | Workbook-level defined name, for example Quantities.  |

## delete_rows

Delete rows starting at the given 1-based row number. Rows below shift up.

```json
{"name": "delete_rows", "arguments": {"row": 2, "session_id": "<session_id>"}}
```

Example response fields include `deleted_rows`, `from_row`, `sheet`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `row` | integer | required | One-based starting row number.  |
| `count` | integer | `1` | Number of rows or columns, at least 1.  |
| `sheet` | string or null | `null` | Exact worksheet name. When optional, defaults to the active sheet.  |

## delete_sheet

Delete a sheet and all its data. A workbook must keep at least one sheet.

```json
{"name": "delete_sheet", "arguments": {"name": "Copy", "session_id": "<session_id>"}}
```

Example response fields include `deleted`, `sheets`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `name` | string | required | Exact sheet name.  |

## export_csv

Export a range (or a sheet's whole used range) to a CSV file.

Formula cells export their formula text; run recalculate_workbook and
read from read_calculated_range if you need computed values instead.
Dates become ISO strings, empty cells become empty fields.

```json
{"name": "export_csv", "arguments": {"csv_path": "C:/QA/sample.csv", "range": "A1:B4", "session_id": "<session_id>"}}
```

Example response fields include `exported`, `range`, `rows`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `csv_path` | string | required | Absolute CSV file path.  |
| `range` | string or null | `null` | A1 rectangle. Omit to use the worksheet's used range.  |
| `sheet` | string or null | `null` | Exact worksheet name. When optional, defaults to the active sheet.  |
| `delimiter` | string | `","` | One character separating CSV fields.  |
| `overwrite` | boolean | `false` | Allow replacing an existing destination.  |

## export_json

Export a range (or a sheet's whole used range) to a JSON file.

With first_row_is_header=true (default) the output is a list of objects
keyed by the header row; otherwise a list of row arrays.

```json
{"name": "export_json", "arguments": {"json_path": "C:/QA/out.json", "range": "A1:B4", "session_id": "<session_id>"}}
```

Example response fields include `exported`, `range`, `records`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `json_path` | string | required | Absolute JSON output path.  |
| `range` | string or null | `null` | A1 rectangle. Omit to use the worksheet's used range.  |
| `sheet` | string or null | `null` | Exact worksheet name. When optional, defaults to the active sheet.  |
| `first_row_is_header` | boolean | `true` | Use unique first-row labels as record keys.  |
| `overwrite` | boolean | `false` | Allow replacing an existing destination.  |

## export_pdf

Export the workbook (or one sheet) to a PDF file via Excel.

Saves the session first. Requires Microsoft Excel on Windows
(uv sync --extra com).

```json
{"name": "export_pdf", "arguments": {"pdf_path": "C:/QA/out.pdf", "session_id": "<session_id>"}}
```

Example response fields include `pdf`, `scope`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `pdf_path` | string | required | Absolute PDF output path.  |
| `sheet` | string or null | `null` | Exact worksheet name. Omit to export the whole workbook.  |
| `overwrite` | boolean | `false` | Allow replacing an existing destination.  |

## fill_formula

Fill a range with a formula, adjusting relative references like Excel's
fill handle.

The formula is written as given to the range's top-left cell and
translated for the rest: '=B2*2' filled into C2:C4 becomes '=B3*2' in C3
and '=B4*2' in C4. Use $ to pin references ('=$B$1*B2').

```json
{"name": "fill_formula", "arguments": {"formula": "=B2*2", "range": "C2:C4", "session_id": "<session_id>"}}
```

Example response fields include `cells`, `filled`, `origin_formula`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `range` | string | required | A1 rectangle such as B2:D8 or Data!B2:D8.  |
| `formula` | string | required | Excel formula using A1 references.  |

## find_in_workbook

Find cells whose value contains the query text (or matches the regex).

Searches one sheet if given, otherwise the whole workbook. Values are
matched against their string form; formulas match on formula text.
Returns up to 500 matches with their cell addresses.

```json
{"name": "find_in_workbook", "arguments": {"query": "Z", "session_id": "<session_id>"}}
```

Example response fields include `count`, `matches`, `truncated`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `query` | string | required | Text or regular expression to locate.  |
| `sheet` | string or null | `null` | Exact worksheet name. Omit to search all sheets.  |
| `regex` | boolean | `false` | Treat search text as a regular expression.  |
| `match_case` | boolean | `false` | Require matching capitalization.  |

## format_as_table

Convert a range into a native Excel table with a built-in style.

The first row of the range must be unique, non-empty headers. Styles are
Excel's built-ins: TableStyleLight1-21, TableStyleMedium1-28, TableStyleDark1-11.

```json
{"name": "format_as_table", "arguments": {"range": "A1:B4", "session_id": "<session_id>", "table_name": "Orders"}}
```

Example response fields include `range`, `style`, `table`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `range` | string | required | A1 rectangle such as B2:D8 or Data!B2:D8.  |
| `style` | string | `"TableStyleMedium9"` | Excel table style such as TableStyleMedium9.  |
| `table_name` | string or null | `null` | Unique Excel table name without spaces.  |
| `banded_rows` | boolean | `true` | Alternate row shading.  |

## freeze_panes

Freeze rows above and columns left of the given cell.

'A2' freezes row 1; 'B1' freezes column A; 'B2' freezes both. Omit cell
(or pass 'A1') to unfreeze.

```json
{"name": "freeze_panes", "arguments": {"cell": "A2", "session_id": "<session_id>"}}
```

Example response fields include `frozen_at`, `sheet`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `cell` | string or null | `null` | First scrolling cell, for example B2 to freeze row 1 and column A.  |
| `sheet` | string or null | `null` | Exact worksheet name. When optional, defaults to the active sheet.  |

## get_cell_format

Inspect a cell's formatting: font, fill, alignment, borders, number
format, dimensions, and merge status.

```json
{"name": "get_cell_format", "arguments": {"cell": "B2", "session_id": "<session_id>"}}
```

Example response fields include `alignment`, `borders`, `cell`, `column_width`, `fill_color`, `font`, `merged_range`, `number_format`, `row_height`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `cell` | string | required | Single A1 cell such as B2 or Data!B2.  |

## get_comments

List all comments on a sheet with their cells, text, and authors.

```json
{"name": "get_comments", "arguments": {"session_id": "<session_id>"}}
```

Example response fields include `comments`, `count`, `sheet`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `sheet` | string or null | `null` | Exact worksheet name. When optional, defaults to the active sheet.  |

## get_formula

Read the formula stored in a cell. formula is null when the cell holds
a plain value instead of a formula.

```json
{"name": "get_formula", "arguments": {"cell": "C4", "session_id": "<session_id>"}}
```

Example response fields include `cell`, `formula`, `is_formula`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `cell` | string | required | Single A1 cell such as B2 or Data!B2.  |

## get_used_range

Get the bounding range of used cells on a sheet, e.g. 'A1:F120'.

```json
{"name": "get_used_range", "arguments": {"session_id": "<session_id>"}}
```

Example response fields include `columns`, `rows`, `sheet`, `used_range`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `sheet` | string or null | `null` | Exact worksheet name. When optional, defaults to the active sheet.  |

## get_workbook_info

Get workbook details: sheet names plus each sheet's used-range dimensions.

```json
{"name": "get_workbook_info", "arguments": {"session_id": "<session_id>"}}
```

Example response fields include `active_sheet`, `path`, `session_id`, `sheet_details`, `sheets`, `unsaved_changes`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |

## history_status

Show how many edits can be undone or redone (up to 20 each).

```json
{"name": "history_status", "arguments": {"session_id": "<session_id>"}}
```

Example response fields include `redo_available`, `undo_available`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |

## import_csv

Import a CSV file into a sheet, starting at start_cell.

With detect_types=true (default), numeric fields become numbers and empty
fields become empty cells; otherwise everything is written as text.
Existing cells in the target area are overwritten.

```json
{"name": "import_csv", "arguments": {"csv_path": "C:/QA/sample.csv", "session_id": "<session_id>", "sheet": "Scratch", "start_cell": "A1"}}
```

Example response fields include `columns`, `imported_rows`, `into`, `sheet`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `csv_path` | string | required | Absolute CSV file path.  |
| `start_cell` | string | `"A1"` | Top-left destination cell, for example A2.  |
| `sheet` | string or null | `null` | Exact worksheet name. When optional, defaults to the active sheet.  |
| `delimiter` | string | `","` | One character separating CSV fields.  |
| `encoding` | string | `"utf-8-sig"` | CSV character encoding.  |
| `detect_types` | boolean | `true` | Convert numeric fields to numbers.  |

## insert_columns

Insert empty columns before the given column ('B' or 1-based index).

Columns at and right of it shift right. Note: formulas are not re-adjusted.

```json
{"name": "insert_columns", "arguments": {"column": "B", "session_id": "<session_id>"}}
```

Example response fields include `before_column`, `inserted_columns`, `sheet`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `column` | string or integer | required | Column letter or one-based number.  |
| `count` | integer | `1` | Number of rows or columns, at least 1.  |
| `sheet` | string or null | `null` | Exact worksheet name. When optional, defaults to the active sheet.  |

## insert_image

Insert a picture with its top-left corner at the given cell.

Supports png, jpg, gif, bmp. Give width_px and/or height_px to resize;
a single dimension scales proportionally. The image file is embedded in
the workbook, so the source file is not needed afterwards.

```json
{"name": "insert_image", "arguments": {"cell": "H2", "image_path": "C:/QA/qa.png", "session_id": "<session_id>"}}
```

Example response fields include `anchor`, `height_px`, `image_index`, `width_px`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `image_path` | string | required | Absolute path to an existing image.  |
| `cell` | string | required | Single A1 cell such as B2 or Data!B2.  |
| `width_px` | number or null | `null` | Image width in pixels.  |
| `height_px` | number or null | `null` | Image height in pixels.  |

## insert_rows

Insert empty rows before the given 1-based row number.

Rows at and below `row` shift down. Note: formulas are not re-adjusted.

```json
{"name": "insert_rows", "arguments": {"row": 2, "session_id": "<session_id>"}}
```

Example response fields include `before_row`, `inserted_rows`, `sheet`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `row` | integer | required | One-based starting row number.  |
| `count` | integer | `1` | Number of rows or columns, at least 1.  |
| `sheet` | string or null | `null` | Exact worksheet name. When optional, defaults to the active sheet.  |

## list_charts

List the charts embedded in a sheet, with the index used by delete_chart.

```json
{"name": "list_charts", "arguments": {"session_id": "<session_id>"}}
```

Example response fields include `charts`, `count`, `sheet`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `sheet` | string or null | `null` | Exact worksheet name. When optional, defaults to the active sheet.  |

## list_images

List the pictures embedded in a sheet, with the index used by delete_image.

```json
{"name": "list_images", "arguments": {"session_id": "<session_id>"}}
```

Example response fields include `count`, `images`, `sheet`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `sheet` | string or null | `null` | Exact worksheet name. When optional, defaults to the active sheet.  |

## list_named_ranges

List the workbook's defined names and the ranges they refer to.

```json
{"name": "list_named_ranges", "arguments": {"session_id": "<session_id>"}}
```

Example response fields include `count`, `named_ranges`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |

## list_open_workbooks

List file sessions and their session_id values on this server. Excludes desktop Excel windows and live connections.

```json
{"name": "list_open_workbooks", "arguments": {}}
```

Example response fields include `result`.


## list_sheets

List all sheets in the workbook, in tab order.

```json
{"name": "list_sheets", "arguments": {"session_id": "<session_id>"}}
```

Example response fields include `result`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |

## live_connect

Connect to a workbook already open in desktop Excel on Windows. Use its absolute .xlsx/.xlsm path. Returns connection_id for live tools.

```json
{"name": "live_connect", "arguments": {"path": "C:/QA/copy.xlsx"}}
```

Example response fields include `connection_id`, `path`, `sheets`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `path` | string | required | Absolute path of the workbook already open in the active Excel instance.  |

## live_disconnect

Forget a live Excel connection and its undo history. Does not close Excel or save the workbook.

```json
{"name": "live_disconnect", "arguments": {"connection_id": "<connection_id>"}}
```

Example response fields include `disconnected`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `connection_id` | string | required | Live connection ID returned by live_connect.  |

## live_read_range

Read current values and formulas in desktop Excel. A single cell returns scalars and a rectangle returns rows. Values are not formatted display strings.

```json
{"name": "live_read_range", "arguments": {"connection_id": "<connection_id>", "range": "J1:K1", "sheet": "Sheet"}}
```

Example response fields include `formulas`, `range`, `sheet`, `values`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `connection_id` | string | required | Live connection ID returned by live_connect.  |
| `sheet` | string | required | Exact worksheet name. When optional, defaults to the active sheet.  |
| `range` | string | required | Unqualified A1 rectangle on sheet, up to 10,000 cells.  |

## live_redo

Reapply the last undone live edit, if those cells have not changed since.

```json
{"name": "live_redo", "arguments": {"connection_id": "<connection_id>"}}
```

Example response fields include `redo_available`, `restored`, `undo_available`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `connection_id` | string | required | Live connection ID returned by live_connect.  |

## live_status

Check that the Excel workbook is still open and show available live undo/redo steps.

```json
{"name": "live_status", "arguments": {"connection_id": "<connection_id>"}}
```

Example response fields include `path`, `redo_available`, `undo_available`, `workbook`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `connection_id` | string | required | Live connection ID returned by live_connect.  |

## live_undo

Revert the last live_write_range edit, if those cells have not changed since.

```json
{"name": "live_undo", "arguments": {"connection_id": "<connection_id>"}}
```

Example response fields include `redo_available`, `restored`, `undo_available`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `connection_id` | string | required | Live connection ID returned by live_connect.  |

## live_write_range

Write a rectangular 2D array directly to an open Excel workbook. Dimensions must exactly match range. Formula strings start with '='. Use live_undo to revert.

```json
{"name": "live_write_range", "arguments": {"connection_id": "<connection_id>", "range": "J1:K1", "sheet": "Sheet", "values": [[12, "=J1*2"]]}}
```

Example response fields include `cells`, `undo_available`, `written`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `connection_id` | string | required | Live connection ID returned by live_connect.  |
| `sheet` | string | required | Exact worksheet name. When optional, defaults to the active sheet.  |
| `range` | string | required | Unqualified A1 rectangle on sheet, up to 10,000 cells.  |
| `values` | array of (array of (string or number or boolean or null)) | required | Rows of cell values, for example [[1,"A"],[2,"B"]]. Leading = starts a formula.  |

## merge_cells

Merge a range into one cell. Only the top-left value is kept.

```json
{"name": "merge_cells", "arguments": {"range": "E1:F1", "session_id": "<session_id>"}}
```

Example response fields include `merged`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `range` | string | required | A1 rectangle such as B2:D8 or Data!B2:D8.  |

## open_in_excel

Open the workbook in a visible Excel window for the user to see.

Saves the session first so Excel shows the latest edits. Edits the user
then makes in Excel do NOT flow back into this session — to continue
editing here afterwards, have the user save and close Excel, then
close_workbook and open_workbook again to reload.

```json
{"name": "open_in_excel", "arguments": {"session_id": "<session_id>"}}
```

Example response fields include `note`, `opened`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |

## open_workbook

Open an existing Excel file (.xlsx or .xlsm) for reading and editing.

Returns session_id for file tools. Use an absolute path. Save changes with
save_workbook. For a workbook open in Excel use live_connect instead.

```json
{"name": "open_workbook", "arguments": {"path": "C:/QA/sample.xlsx"}}
```

Example response fields include `active_sheet`, `path`, `session_id`, `sheets`, `unsaved_changes`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `path` | string | required | Absolute workbook path ending in .xlsx or .xlsm.  |

## protect_sheet

Protect a sheet so locked cells cannot be edited in Excel.

All cells are locked by default — use set_cell_locked(range, locked=false)
BEFORE protecting to keep specific cells editable. The allow_* flags let
users still format, sort, or filter while protected. A password (optional)
is required to unprotect in Excel; note this is Excel's standard sheet
protection, a deterrent rather than encryption.

```json
{"name": "protect_sheet", "arguments": {"session_id": "<session_id>", "sheet": "Sheet"}}
```

Example response fields include `allows`, `password_set`, `protected`, `sheet`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `sheet` | string or null | `null` | Exact worksheet name. When optional, defaults to the active sheet.  |
| `password` | string or null | `null` | Optional worksheet protection password. This does not encrypt the file.  |
| `allow_select_locked_cells` | boolean | `true` | Permit selecting locked cells.  |
| `allow_formatting` | boolean | `false` | Permit formatting on the protected sheet.  |
| `allow_sorting` | boolean | `false` | Permit sorting on the protected sheet.  |
| `allow_filtering` | boolean | `false` | Permit filtering on the protected sheet.  |

## read_calculated_range

Read computed formula results (cached values) from the saved file.

Reads the last saved copy on disk, so run recalculate_workbook first —
formula cells that were never calculated come back null with a hint.
Non-formula cells return their stored values as usual. Truncates at
10,000 cells with a next_range cursor, like read_range.

```json
{"name": "read_calculated_range", "arguments": {"range": "C2:C4", "session_id": "<session_id>"}}
```

Example response fields include `from_last_save`, `range`, `truncated`, `values`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `range` | string | required | A1 rectangle such as B2:D8 or Data!B2:D8.  |

## read_cell

Read one cell's value. cell is A1 notation, e.g. 'B2' or 'Sheet1!B2'.

Returns the stored value; for formula cells this is the formula text
(e.g. '=SUM(A1:A5)'), since files edited outside Excel hold no cached result.

```json
{"name": "read_cell", "arguments": {"cell": "B2", "session_id": "<session_id>"}}
```

Example response fields include `range`, `value`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `cell` | string | required | Single A1 cell such as B2 or Data!B2.  |

## read_range

Read a rectangular range as a 2D array (rows of cell values).

Large ranges are truncated at 10,000 cells; the response then includes
truncated=true and next_range to continue reading from.

```json
{"name": "read_range", "arguments": {"range": "A1:B5", "session_id": "<session_id>"}}
```

Example response fields include `range`, `truncated`, `values`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `range` | string | required | A1 rectangle such as B2:D8 or Data!B2:D8.  |

## read_sheet

Read a whole sheet's used range. Omit sheet to read the active sheet.

With first_row_is_header=true, returns records as a list of dicts keyed by
the header row. Truncates at 10,000 cells like read_range.

```json
{"name": "read_sheet", "arguments": {"session_id": "<session_id>"}}
```

Example response fields include `range`, `truncated`, `values`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `sheet` | string or null | `null` | Exact worksheet name. When optional, defaults to the active sheet.  |
| `first_row_is_header` | boolean | `false` | Use unique first-row labels as record keys.  |

## recalculate_workbook

Recalculate all formulas using a hidden desktop Excel instance and
cache the results in the file, so read_calculated_range can return
computed values.

Saves the session to disk first (flushing pending edits), then opens the
file invisibly in Excel, recalculates, and saves. The in-memory session
keeps formulas as text; only the file on disk gains cached results.
Requires Microsoft Excel on Windows (uv sync --extra com).

```json
{"name": "recalculate_workbook", "arguments": {"session_id": "<session_id>"}}
```

Example response fields include `hint`, `recalculated`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |

## redo_change

Reapply the latest undone edit in this workbook session.

```json
{"name": "redo_change", "arguments": {"session_id": "<session_id>"}}
```

Example response fields include `redo_available`, `restored`, `undo_available`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |

## remove_duplicates

Delete duplicate rows within a range, keeping each first occurrence.

columns lists the sheet column letters that decide uniqueness, e.g.
["A","C"] (each must fall inside the range); omit to compare whole rows.
Text comparison ignores case, like Excel's Remove Duplicates. Set
has_header=true to leave the range's first row in place. Remaining rows
shift up and the freed rows at the bottom are cleared. Only values are
compared and moved, not formatting.

```json
{"name": "remove_duplicates", "arguments": {"has_header": true, "range": "A1:B5", "session_id": "<session_id>"}}
```

Example response fields include `range`, `remaining`, `removed`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `range` | string | required | A1 rectangle such as B2:D8 or Data!B2:D8.  |
| `columns` | array of (string) or null | `null` | List of column letters for duplicate comparison. Omit to compare all.  |
| `has_header` | boolean | `false` | Exclude the first row from the operation.  |

## remove_hyperlink

Remove the hyperlink from a cell. The cell value and formatting stay.

```json
{"name": "remove_hyperlink", "arguments": {"cell": "D1", "session_id": "<session_id>"}}
```

Example response fields include `cell`, `hyperlink`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `cell` | string | required | Single A1 cell such as B2 or Data!B2.  |

## rename_sheet

Rename a sheet. Note: formulas referencing the old name are not rewritten.

```json
{"name": "rename_sheet", "arguments": {"name": "Temp", "new_name": "Scratch", "session_id": "<session_id>"}}
```

Example response fields include `renamed`, `sheets`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `name` | string | required | Existing source worksheet name.  |
| `new_name` | string | required | New unique worksheet name, at most 31 characters.  |

## replace_in_range

Replace text in every matching cell within a range.

Only text (string) cells are modified; numbers, dates, and formulas are
left untouched. With regex=True, `replace` may use groups like \1.

```json
{"name": "replace_in_range", "arguments": {"find": "Z", "range": "A2:A4", "replace": "C", "session_id": "<session_id>"}}
```

Example response fields include `cells_changed`, `range`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `range` | string | required | A1 rectangle such as B2:D8 or Data!B2:D8.  |
| `find` | string | required | Text or regular expression to replace.  |
| `replace` | string | required | Replacement text.  |
| `regex` | boolean | `false` | Treat search text as a regular expression.  |
| `match_case` | boolean | `false` | Require matching capitalization.  |

## run_macro

Run a VBA macro in the workbook via Excel, then reload the session so
changes the macro made are visible to the other tools.

Only .xlsm workbooks can hold macros. macro_name is the procedure name
(e.g. 'FormatReport' or 'Module1.FormatReport'); args are passed through.
The workbook is saved after the macro runs. Requires Microsoft Excel on
Windows (uv sync --extra com), and macros must be trusted for automation.
 Requires EXCEL_MCP_ALLOW_MACROS=1 and a trusted workbook. Macro side effects cannot be undone.

```json
{"name": "run_macro", "arguments": {"args": [41], "macro_name": "QA_Add", "session_id": "<session_id>"}}
```

Example response fields include `macro`, `result`, `session_reloaded`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session opened on a trusted .xlsm that already contains the requested procedure.  |
| `macro_name` | string | required | Trusted procedure in this workbook, for example Module1.QA_Add.  |
| `args` | array of (JSON value) or null | `null` | Positional VBA arguments in declaration order.  |

## save_workbook

Write the workbook's in-memory changes to its file on disk.

```json
{"name": "save_workbook", "arguments": {"session_id": "<session_id>"}}
```

Example response fields include `path`, `saved`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |

## save_workbook_as

Save a copy at an unused absolute path and switch the session to it. Keep the same extension. This does not create VBA modules.

```json
{"name": "save_workbook_as", "arguments": {"new_path": "C:/QA/copy.xlsx", "session_id": "<session_id>"}}
```

Example response fields include `path`, `saved`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `new_path` | string | required | Unused absolute destination path. The session switches to this file.  |

## set_active_sheet

Set which sheet unqualified ranges like 'A1:C10' refer to.

```json
{"name": "set_active_sheet", "arguments": {"name": "Sheet", "session_id": "<session_id>"}}
```

Example response fields include `active_sheet`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `name` | string | required | Exact sheet name.  |

## set_alignment

Set text alignment on a range.

horizontal: left, center, right, justify. vertical: top, center, bottom.
text_rotation: degrees 0-180.

```json
{"name": "set_alignment", "arguments": {"horizontal": "center", "range": "B2:B4", "session_id": "<session_id>"}}
```

Example response fields include `cells`, `formatted`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `range` | string | required | A1 rectangle such as B2:D8 or Data!B2:D8.  |
| `horizontal` | string or null | `null` | Horizontal alignment such as center.  |
| `vertical` | string or null | `null` | Vertical alignment such as top.  |
| `wrap_text` | boolean or null | `null` | Wrap long text within the cell.  |
| `text_rotation` | integer or null | `null` | Rotation in degrees from 0 to 180.  |

## set_auto_filter

Add Excel's filter dropdowns to a data range (one filter per sheet).

range should cover the header row plus data, e.g. 'A1:D50'; omit it to
use the sheet's whole used range. Pass remove=true to clear the sheet's
filter. This adds the filter UI — choosing filter values happens in Excel.

```json
{"name": "set_auto_filter", "arguments": {"range": "A1:B4", "session_id": "<session_id>"}}
```

Example response fields include `auto_filter`, `sheet`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `range` | string or null | `null` | A1 rectangle. Omit to use the worksheet's used range.  |
| `sheet` | string or null | `null` | Exact worksheet name. When optional, defaults to the active sheet.  |
| `remove` | boolean | `false` | Clear the worksheet filter instead of adding one.  |

## set_borders

Draw borders on a range.

edges: ["all"] (default) borders every cell on all sides, ["outline"] only
the range perimeter, or any of ["top","bottom","left","right"] applied to
every cell. style: thin, medium, thick, double, dashed, dotted, hair.

```json
{"name": "set_borders", "arguments": {"range": "B2:B4", "session_id": "<session_id>", "style": "thin"}}
```

Example response fields include `cells`, `formatted`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `range` | string | required | A1 rectangle such as B2:D8 or Data!B2:D8.  |
| `style` | string | `"thin"` | Border line style such as thin.  |
| `color` | string | `"black"` | Named color or #RRGGBB.  |
| `edges` | array of (string) or null | `null` | Border edges, for example ["outline"].  |

## set_cell_locked

Mark cells as locked or unlocked. Takes effect only while the sheet is
protected (protect_sheet); all cells start locked, so unlock the cells
users should edit, then protect the sheet.

```json
{"name": "set_cell_locked", "arguments": {"locked": false, "range": "B2:B4", "session_id": "<session_id>"}}
```

Example response fields include `cells`, `locked`, `range`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `range` | string | required | A1 rectangle such as B2:D8 or Data!B2:D8.  |
| `locked` | boolean | required | Lock cells when sheet protection is enabled.  |

## set_column_width

Set the width of one column ('B') or a span ('B:D'). Width is in
Excel character units (default column width is about 8.4).

```json
{"name": "set_column_width", "arguments": {"columns": "A", "session_id": "<session_id>", "width": 18}}
```

Example response fields include `columns`, `sheet`, `width`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `columns` | string | required | Column letter or inclusive span such as B:D.  |
| `width` | number | required | Width in Excel character units.  |
| `sheet` | string or null | `null` | Exact worksheet name. When optional, defaults to the active sheet.  |

## set_fill_color

Set a solid background fill on every cell in a range.

color accepts hex ('#FFFF00') or names like yellow, light_blue, light_gray.
Pass 'none' to remove the fill.

```json
{"name": "set_fill_color", "arguments": {"color": "yellow", "range": "B2:B4", "session_id": "<session_id>"}}
```

Example response fields include `cells`, `formatted`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `range` | string | required | A1 rectangle such as B2:D8 or Data!B2:D8.  |
| `color` | string | required | Named color or #RRGGBB.  |

## set_font

Set font properties on every cell in a range. Only the properties you
pass are changed; others are preserved.

color accepts hex ('#FF0000') or names like red, blue, white, dark_blue.

```json
{"name": "set_font", "arguments": {"bold": true, "range": "B2:B4", "session_id": "<session_id>"}}
```

Example response fields include `cells`, `formatted`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `range` | string | required | A1 rectangle such as B2:D8 or Data!B2:D8.  |
| `bold` | boolean or null | `null` | Enable bold text.  |
| `italic` | boolean or null | `null` | Enable italic text.  |
| `underline` | boolean or null | `null` | Enable underlining.  |
| `strikethrough` | boolean or null | `null` | Draw a line through text.  |
| `size` | number or null | `null` | Font size in points.  |
| `color` | string or null | `null` | Named color or #RRGGBB.  |
| `font_name` | string or null | `null` | Installed font family such as Calibri.  |

## set_formula

Write an Excel formula to one cell, e.g. 'SUM(B2:B10)' (leading '='
optional).

Formulas are stored, not calculated — Excel evaluates them when the file
is next opened. Reading the cell back returns the formula text.

```json
{"name": "set_formula", "arguments": {"cell": "C2", "formula": "=B2*2", "session_id": "<session_id>"}}
```

Example response fields include `cell`, `formula`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `cell` | string | required | Single A1 cell such as B2 or Data!B2.  |
| `formula` | string | required | Excel formula using A1 references.  |

## set_hyperlink

Turn a cell into a hyperlink.

url can be external ('https://example.com', 'mailto:a@b.com') or internal
to the workbook with a '#' prefix ('#Sheet2!A1'). display sets the cell
text; if omitted, an empty cell shows the url. The cell is styled as a
link (blue, underlined).

```json
{"name": "set_hyperlink", "arguments": {"cell": "D1", "session_id": "<session_id>", "url": "https://example.org"}}
```

Example response fields include `cell`, `display`, `url`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `cell` | string | required | Single A1 cell such as B2 or Data!B2.  |
| `url` | string | required | External URL or internal target such as #Sheet2!A1.  |
| `display` | string or null | `null` | Visible link label.  |

## set_number_format

Set the number format for a range.

Accepts an alias — general, integer, decimal, currency, percent, date,
datetime, time, text, scientific — or any Excel format code like
'#,##0.00 "kg"' or '€#,##0.00'.

```json
{"name": "set_number_format", "arguments": {"number_format": "integer", "range": "B2:B4", "session_id": "<session_id>"}}
```

Example response fields include `cells`, `formatted`, `number_format`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `range` | string | required | A1 rectangle such as B2:D8 or Data!B2:D8.  |
| `number_format` | string | required | Format alias such as percent or an Excel code such as #,##0.00.  |

## set_row_height

Set the height of one row ('2') or a span ('2:5'), in points.

```json
{"name": "set_row_height", "arguments": {"height": 24, "rows": "1", "session_id": "<session_id>"}}
```

Example response fields include `height`, `rows`, `sheet`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `rows` | string | required | Row number as text or inclusive span such as 2:5.  |
| `height` | number | required | Height in points.  |
| `sheet` | string or null | `null` | Exact worksheet name. When optional, defaults to the active sheet.  |

## sort_range

Sort the rows of a range by one column's values.

by_column is the sheet column letter (e.g. 'B') and must fall inside the
range. Set has_header=true if the range's first row is a header to keep in
place. Numbers and dates sort before text; blank cells always sort last.
Only values move — formatting stays put, and formulas move as text (their
relative references are NOT adjusted). For multi-key sorts, call once per
key from least to most significant column (the sort is stable).

```json
{"name": "sort_range", "arguments": {"by_column": "A", "has_header": true, "range": "A1:B5", "session_id": "<session_id>"}}
```

Example response fields include `by_column`, `descending`, `rows`, `sorted`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `range` | string | required | A1 rectangle such as B2:D8 or Data!B2:D8.  |
| `by_column` | string | required | Absolute worksheet column letter inside the range.  |
| `descending` | boolean | `false` | Sort highest to lowest.  |
| `has_header` | boolean | `false` | Exclude the first row from the operation.  |

## undo_change

Undo one file session change. Undoing a save may restore previous disk contents.
Save As undo switches back to the source and keeps both files. First save keeps the file.
External changes can block undo. Use live_undo for live writes.

```json
{"name": "undo_change", "arguments": {"session_id": "<session_id>"}}
```

Example response fields include `redo_available`, `restored`, `undo_available`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |

## unmerge_cells

Unmerge a previously merged range (must match the merged area exactly).

```json
{"name": "unmerge_cells", "arguments": {"range": "E1:F1", "session_id": "<session_id>"}}
```

Example response fields include `unmerged`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `range` | string | required | A1 rectangle such as B2:D8 or Data!B2:D8.  |

## unprotect_sheet

Remove sheet protection (no password needed here — this edits the file
directly, unlike Excel's UI).

```json
{"name": "unprotect_sheet", "arguments": {"session_id": "<session_id>", "sheet": "Sheet"}}
```

Example response fields include `protected`, `sheet`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `sheet` | string or null | `null` | Exact worksheet name. When optional, defaults to the active sheet.  |

## write_cell

Write a value to one cell. Strings starting with '=' are stored as formulas.

Pass null to clear the cell. Dates should be ISO strings; they are stored
as text unless the cell already has a date number format.

```json
{"name": "write_cell", "arguments": {"cell": "B2", "session_id": "<session_id>", "value": 5}}
```

Example response fields include `value`, `written`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `cell` | string | required | Single A1 cell such as B2 or Data!B2.  |
| `value` | string or integer or number or boolean or null | required | Text, number, boolean or null to clear. Leading = starts a formula.  |

## write_range

Write a 2D array of values starting at start_cell (top-left corner).

values is a list of rows, e.g. [["Name","Age"],["Ana",31]]. Strings starting
with '=' are stored as formulas. null leaves a gap (clears that cell).

```json
{"name": "write_range", "arguments": {"session_id": "<session_id>", "start_cell": "A1", "values": [["Name", "Qty"], ["B", 2], ["A", 1], ["A", 1]]}}
```

Example response fields include `columns`, `rows`, `written`.

| Argument | Type | Required or default | Meaning |
|---|---|---|---|
| `session_id` | string | required | File session ID returned by open_workbook or create_workbook.  |
| `start_cell` | string | required | Top-left destination cell, for example A2.  |
| `values` | array of (array of (string or number or boolean or null)) | required | Rows of cell values, for example [[1,"A"],[2,"B"]]. Leading = starts a formula.  |
