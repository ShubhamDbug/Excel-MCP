"""Field descriptions shared by MCP discovery and the generated reference."""
import json
from pathlib import Path
from mcp.types import ToolAnnotations

EXAMPLES = json.loads(Path(__file__).with_name("examples.json").read_text(encoding="utf8"))
FIELDS = dict(line.split("|",1) for line in """
session_id|File session ID returned by open_workbook or create_workbook.
connection_id|Live connection ID returned by live_connect.
path|Absolute workbook path ending in .xlsx or .xlsm.
new_path|Unused absolute destination path. The session switches to this file.
sheet|Exact worksheet name. When optional, defaults to the active sheet.
range|A1 rectangle such as B2:D8 or Data!B2:D8.
cell|Single A1 cell such as B2 or Data!B2.
start_cell|Top-left destination cell, for example A2.
value|Text, number, boolean or null to clear. Leading = starts a formula.
values|Rows of cell values, for example [[1,"A"],[2,"B"]]. Leading = starts a formula.
name|Exact sheet name.
new_name|New unique worksheet name, at most 31 characters.
index|Zero-based tab position. Omit to append.
column|Column letter or one-based number.
columns|Column letter or inclusive span such as B:D.
row|One-based starting row number.
rows|Row number as text or inclusive span such as 2:5.
count|Number of rows or columns, at least 1.
formula|Excel formula using A1 references.
author|Name shown on the note.
text|Nonempty note text.
url|External URL or internal target such as #Sheet2!A1.
display|Visible link label.
query|Text or regular expression to locate.
regex|Treat search text as a regular expression.
match_case|Require matching capitalization.
find|Text or regular expression to replace.
replace|Replacement text.
first_row_is_header|Use unique first-row labels as record keys.
has_header|Exclude the first row from the operation.
by_column|Absolute worksheet column letter inside the range.
descending|Sort highest to lowest.
remove|Clear the worksheet filter instead of adding one.
validation_type|Input constraint. List uses options or formula, custom uses formula.
operator|Comparison operator, for example greaterThan or between.
options|Allowed dropdown labels.
allow_blank|Accept empty cells.
error_message|Message for invalid input.
prompt|Input guidance displayed by Excel.
rule_type|Conditional format rule. See the tool description for associated fields.
colors|Ordered color stops or bar color.
color|Named color or #RRGGBB.
fill_color|Background for matching cells.
font_color|Text color for matching cells.
font_name|Installed font family such as Calibri.
size|Font size in points.
bold|Enable bold text.
italic|Enable italic text.
underline|Enable underlining.
strikethrough|Draw a line through text.
edges|Border edges, for example ["outline"].
style|Border line style such as thin.
horizontal|Horizontal alignment such as center.
vertical|Vertical alignment such as top.
wrap_text|Wrap long text within the cell.
text_rotation|Rotation in degrees from 0 to 180.
number_format|Format alias such as percent or an Excel code such as #,##0.00.
width|Width in Excel character units.
height|Height in points.
preset|Named formatting preset.
table_name|Unique Excel table name without spaces.
banded_rows|Alternate row shading.
chart_type|Chart family.
data_range|Source rectangle with one series per column.
categories_range|Category labels or scatter X values, excluding headers.
position|Top-left chart anchor cell.
title|Chart title.
x_title|Horizontal axis title.
y_title|Vertical axis title.
data_includes_headers|Treat first data row as series names.
width_cm|Chart width in centimeters.
height_cm|Chart height in centimeters.
chart_index|Zero-based index from list_charts on this sheet.
image_index|Zero-based index from list_images on this sheet.
image_path|Absolute path to an existing image.
width_px|Image width in pixels.
height_px|Image height in pixels.
locked|Lock cells when sheet protection is enabled.
password|Optional worksheet protection password. This does not encrypt the file.
allow_filtering|Permit filtering on the protected sheet.
allow_formatting|Permit formatting on the protected sheet.
allow_select_locked_cells|Permit selecting locked cells.
allow_sorting|Permit sorting on the protected sheet.
csv_path|Absolute CSV file path.
json_path|Absolute JSON output path.
pdf_path|Absolute PDF output path.
encoding|CSV character encoding.
delimiter|One character separating CSV fields.
detect_types|Convert numeric fields to numbers.
overwrite|Allow replacing an existing destination.
discard_changes|Discard unsaved file edits when closing.
macro_name|Trusted procedure in this workbook, for example Module1.QA_Add.
args|Positional VBA arguments in declaration order.
""".strip().splitlines())

def describe(t, reads):
    from .tools.analysis import VALIDATION_TYPES
    from .tools.charts import CHART_TYPES
    from .tools.formatting import STYLE_PRESETS
    n=t.name
    schema=t.inputSchema
    schema["additionalProperties"]=False
    schema["examples"]=[EXAMPLES[n]["arguments"]]
    fields=schema["properties"]
    for k,p in fields.items():
        p["description"]=FIELDS[k]
    for key,choices in dict(validation_type=sorted(VALIDATION_TYPES),chart_type=list(CHART_TYPES),
                            preset=list(STYLE_PRESETS),rule_type=["color_scale","data_bar","cell_value","formula"]).items():
        if key in fields:
            fields[key]["enum"]=choices
    if n in ("write_range","append_rows","live_write_range"):
        fields["values"]["items"]["items"]={"anyOf":[{"type":k} for k in ("string","number","boolean","null")]}
        fields["values"]["minItems"]=1
    if n.startswith("live_") and "range" in fields:
        fields["range"]["description"]="Unqualified A1 rectangle on sheet, up to 10,000 cells."
    if n in ("add_data_validation","apply_conditional_formatting"):
        fields["values"]["description"]="Comparison operands. Supply two for between or notBetween and one for other comparisons."
    if n in ("define_named_range","delete_named_range"):
        fields["name"]["description"]="Workbook-level defined name, for example Quantities."
    if n=="remove_duplicates":
        fields["columns"]["description"]="List of column letters for duplicate comparison. Omit to compare all."
    if n=="format_as_table":
        fields["style"]["description"]="Excel table style such as TableStyleMedium9."
    if n=="export_pdf":
        fields["sheet"]["description"]="Exact worksheet name. Omit to export the whole workbook."
    if n=="find_in_workbook":
        fields["sheet"]["description"]="Exact worksheet name. Omit to search all sheets."
    if n in ("export_csv","export_json","set_auto_filter"):
        fields["range"]["description"]="A1 rectangle. Omit to use the worksheet's used range."
    if n=="run_macro":
        fields["session_id"]["description"]="File session opened on a trusted .xlsm that already contains the requested procedure."
    if n=="add_sheet":
        fields["name"]["description"]="New unique worksheet name, at most 31 characters."
    if n in ("copy_sheet","rename_sheet"):
        fields["name"]["description"]="Existing source worksheet name."
    if n=="live_connect":
        fields["path"]["description"]="Absolute path of the workbook already open in the active Excel instance."
    if n=="freeze_panes":
        fields["cell"]["description"]="First scrolling cell, for example B2 to freeze row 1 and column A."
    t.title=n.replace("_"," ").capitalize()
    t.annotations=ToolAnnotations(readOnlyHint=n in reads,
        destructiveHint=n not in reads and n not in {"open_workbook","live_connect","create_workbook"},
        openWorldHint=n in {"run_macro","open_in_excel","recalculate_workbook","export_pdf"} or n.startswith("live_"))
    if n=="run_macro":
        t.description+=" Requires EXCEL_MCP_ALLOW_MACROS=1 and a trusted workbook. Macro side effects cannot be undone."
    t.description=t.description.strip()+"\nExample arguments: "+json.dumps(EXAMPLES[n]["arguments"],separators=(",",":"))
    return t
