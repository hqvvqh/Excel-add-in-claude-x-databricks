"""Claude's tools for everything around the cells: sheets, rows, sorting, rules, pivot tables, shapes. The page carries them out (pane/edit.js, and pane/check.js for LOOKS).
Each one: name, step in the page, what it does, its properties, which of them are needed."""
S, N, B = {"type": "string"}, {"type": "number"}, {"type": "boolean"}
SHEET = {"type": "string", "description": "Sheet name. Default: active sheet"}
RANGE = {"type": "string", "description": "A1 address without the sheet name, e.g. B2:F20"}
COLOR = {"type": "string", "description": "Hex colour, e.g. #1F4E79"}
VALUE = {"type": ["number", "string"], "description": "A number, a text, a date as YYYY-MM-DD, or a formula that starts with ="}


def one_of(*names, **more):
    return {"type": "string", "enum": list(names), **more}


def some(item, text=""):
    return {"type": "array", "items": item} | ({"description": text} if text else {})


def record(needed=(), **props):
    return {"type": "object", "properties": props, "required": list(needed)}


SHOW_AS = ("percent_of_total", "percent_of_column", "percent_of_row", "percent_of_parent_row", "percent_of_parent_column", "percent_of", "difference_from", "percent_difference_from",
           "running_total", "percent_running_total", "rank_up", "rank_down")
SIDE = record([], workbook={**S, "description": "One of `other_workbooks`. Default: the workbook of this chat"}, sheet=SHEET, range={**RANGE, "description": "With the header row"}, table={**S, "description": "Name of an Excel table, instead of range"})
LOOKS = [
    ("excel_calculate", "calculate",
     "Calculate with the cells without writing anything: Excel works out each formula and gives the result. Use this for every sum, count, average or check on more than a few cells, "
     "instead of reading the cells and adding up yourself. It is exact, and fast on hundreds of thousands of rows. Totals for each group in one formula: =GROUPBY(Data!B2:B90000,Data!F2:F90000,SUM). "
     "SUMIFS, FILTER, UNIQUE, SORTBY, TAKE, LET and XLOOKUP work too. Dates come back as Excel numbers: use TEXT for a readable one.",
     {"sheet": {**SHEET, "description": "Sheet for addresses without a sheet name. Default: active sheet"}, "formulas": some(S, "1 to 50, each at most 255 characters, in English with commas, e.g. =SUMIFS(Data!F:F,Data!B:B,\"S1\")")}, ["formulas"]),
    ("excel_trace", "trace",
     "Follow a number through the formulas, also across sheets. uses: where it comes from, down to the cells that somebody typed. used_by: which cells change when this one changes, e.g. before you change or delete it. "
     "Each step has its value, so you can see where a wrong number starts.",
     {"sheet": SHEET, "cell": {**S, "description": "A cell or a range, e.g. Report!D20"}, "direction": one_of("uses", "used_by"), "depth": {**N, "description": "How many steps, 1 to 10. Default: 3"}}, ["cell", "direction"]),
    ("excel_check", "check",
     "Check a workbook for what goes wrong in reports: errors, numbers typed over a formula, a formula that differs from its neighbours, totals that leave out a row, numbers stored as text, "
     "amounts typed inside formulas, links to other files. Also what others would see when the file is sent: hidden sheets and columns, notes, filters. Changes nothing.",
     {"sheets": some(S, "Default: all, also hidden ones")}, []),
    ("excel_compare", "compare",
     "Compare two tables: sheets, tables or ranges, also of another open workbook. With keys it finds the rows that belong together in any order, and tells which values differ, which rows are on one side only, and the totals of both sides. "
     "Without keys it compares cell by cell, for two versions of the same sheet. Use this instead of reading both.",
     {"left": SIDE, "right": SIDE, "keys": some(S, "Columns that tell which row it is, e.g. Store and Month"),
      "match": {"type": "object", "description": "Columns with another name on the right, as {left name: right name}", "additionalProperties": S},
      "columns": some(S, "Compare only these (names on the left). Default: all that both have"), "tolerance": {**N, "description": "Smaller differences count as equal, e.g. 1 for rounding"},
      "add_up": {**B, "description": "Add up rows with the same keys first, e.g. sales lines against a total for each store"},
      "to_sheet": {**S, "description": "Also put the full list of differences as a table on a new sheet with this name. Only when the user wants the list"}}, ["left", "right"]),
]
TOOLS = [
    ("excel_sheet", "sheet",
     "Add, copy, delete or change a sheet: rename, move, hide or show it, colour its tab, show gridlines, protect it. "
     "A deleted sheet cannot be brought back, so the user is asked first.",
     {"action": one_of("add", "copy", "change", "delete", "protect", "unprotect"), "sheet": SHEET,
      "new_name": {**S, "description": "add, copy: name of the new sheet. change: rename to this"},
      "position": {**N, "description": "Place among the sheets, 1 is the first"}, "visible": B,
      "tab_color": {**S, "description": "Hex colour, or 'none'"}, "gridlines": B}, ["action"]),
    ("excel_copy_sheets", "copy_sheets",
     "Copy whole sheets of another workbook to the end of this one, in seconds. Excel does it, so formulas, formats, tables, charts, widths and the page setup come along. "
     "The other workbook may be open or a closed file, and is not changed. Sheets that belong together go in one call: then their formulas point at each other here too. "
     "Without sheets: only which sheets it has. The answer says under which name each sheet came, and what still reads the other file.",
     {"workbook": {**S, "description": "Name of an open workbook, e.g. Budget.xlsx, or the full path of a file"}, "sheets": some(S, "Names of the sheets")}, ["workbook"]),
    ("excel_rows_columns", "lines",
     "Insert, delete, hide, show, group, resize or fit whole rows or columns, or freeze panes. After a delete it tells which formulas broke.",
     {"action": one_of("insert", "delete", "hide", "show", "group", "ungroup", "resize", "autofit", "freeze", "unfreeze"), "sheet": SHEET,
      "range": {**S, "description": "Rows such as 5:8 or columns such as C:D. insert adds as many as this, before it. "
                                    "freeze: the first cell that scrolls, e.g. B2 freezes row 1 and column A"},
      "size": {**N, "description": "resize: points for rows, characters for columns"}}, ["action"]),
    ("excel_cells", "cells",
     "Clear, copy, move, merge, insert or delete cells, find and replace, remove duplicate rows, add or remove links. "
     "copy is also the way to fill a formula or a format down: its relative references move along.",
     {"action": one_of("clear", "copy", "move", "merge", "unmerge", "insert", "delete", "replace", "remove_duplicates", "link", "unlink"),
      "sheet": SHEET, "range": RANGE,
      "to": {**S, "description": "copy, move: top-left cell of the destination, e.g. H2 or 'Sheet 2'!A1. copy: a larger range is filled"},
      "what": one_of("contents", "all", "values", "formulas", "formats", "column_widths", "values_and_number_formats",
                     description="clear: contents (default), formats or all. copy: all (default) or one of the other parts"),
      "transpose": B, "shift": one_of("down", "right", "up", "left", description="insert: down (default) or right. delete: up (default) or left"),
      "find": S, "replace_with": S, "match_case": B, "whole_cell": B,
      "columns": some(S, "remove_duplicates: headers that must be the same. Default: all"), "has_headers": {**B, "description": "Default true"},
      "address": {**S, "description": "link: a web address, a file or mailto:"}, "place": {**S, "description": "link inside the workbook, e.g. Report!A1"},
      "text": S, "tip": S}, ["action"]),
    ("excel_sort", "sort", "Sort the rows of a table or a range. Give the whole width of the data, so that rows stay together.",
     {"sheet": SHEET, "table": S, "range": RANGE, "by": some(record(["column"], column={**S, "description": "Header, or letter"}, descending=B)),
      "has_headers": {**B, "description": "Default true"}, "only_these_columns": {**B, "description": "Sort a part of the columns, although the ones beside it are filled"}}, ["by"]),
    ("excel_filter", "filter",
     "Filter a table or a range (with its header row) on one column; call it again for another column. With clear it shows all rows again.",
     {"sheet": SHEET, "table": S, "range": RANGE, "column": {**S, "description": "Header, or letter"}, "values": some(S, "Show only these, as the cells display them"),
      "operator": one_of("=", "<>", ">", "<", ">=", "<=", "between", "contains", "not_contains", "begins_with", "top", "bottom", "blank", "not_blank"),
      "value": VALUE, "value2": VALUE, "clear": B}, []),
    ("excel_conditional_format", "rules",
     "Colour cells by a rule (conditional formatting), so that the colours follow the numbers. list shows the rules, delete takes its index.",
     {"action": one_of("list", "add", "delete", "clear"), "sheet": SHEET, "range": RANGE,
      "kind": one_of("cell", "formula", "text", "top", "bottom", "above_average", "below_average", "duplicate", "unique", "blank", "not_blank", "error",
                     "color_scale", "data_bar", "icons"),
      "operator": one_of("=", "<>", ">", "<", ">=", "<=", "between", "not_between"), "value": VALUE, "value2": VALUE,
      "formula": {**S, "description": "As it is for the first cell of the range, e.g. =$C2>$D2"}, "text": S, "rank": N, "percent": B,
      "colors": some(COLOR, "color_scale: 2 or 3 colours, from low to high"), "icons": one_of("arrows", "traffic_lights", "flags", "signs", "symbols", "ratings"),
      "fill": COLOR, "color": {**COLOR, "description": "Text colour, or the colour of a data_bar"}, "bold": B, "index": N}, ["action"]),
    ("excel_validation", "validation",
     "Dropdown lists and other checks on what may be typed in cells. Values that are there already are not checked.",
     {"action": one_of("get", "set", "clear"), "sheet": SHEET, "range": RANGE, "kind": one_of("list", "whole", "decimal", "date", "length", "formula"),
      "items": some(S, "list: the choices"), "source": {**S, "description": "list: the cells that hold the choices, e.g. Lists!A2:A20, or a name"},
      "operator": one_of("between", "not_between", "=", "<>", ">", "<", ">=", "<="), "value": VALUE, "value2": VALUE,
      "formula": {**S, "description": "As it is for the first cell of the range"}, "alert": one_of("stop", "warning", "information"),
      "input_title": S, "input_message": S, "error_title": S, "error_message": S}, ["action", "range"]),
    ("excel_table", "table",
     "Make a range into an Excel table, change one (name, style, size, totals row), or turn it into normal cells again.",
     {"action": one_of("create", "change", "to_range"), "sheet": SHEET, "table": S, "range": {**RANGE, "description": "create: with the header row. change: the new size"},
      "new_name": S, "style": {**S, "description": "e.g. TableStyleLight1 or TableStyleMedium2"}, "has_headers": {**B, "description": "Default true"}, "show_totals": B,
      "totals": {"type": "object", "description": "Header to function, e.g. {\"Sales\": \"Sum\"}",
                 "additionalProperties": one_of("None", "Sum", "Average", "Count", "CountNumbers", "Min", "Max")}}, ["action"]),
    ("excel_name", "name", "Give a name to cells or a formula, change it, or delete it.",
     {"action": one_of("set", "delete"), "name": S, "refers_to": {**S, "description": "e.g. Sheet1!B2:B20 or =0.08"}, "sheet": SHEET}, ["action", "name"]),
    ("excel_pivot", "pivot",
     "Create, read, change, refresh or delete a pivot table. rows, columns, filters and values each replace what was there; leave one out to keep it. "
     "It can also group dates by month or year, show a value as a share or against the period before, calculate with columns, and sort by a value.",
     {"action": one_of("create", "read", "change", "refresh", "delete"), "name": S,
      "source": {**S, "description": "Table name, or a range with headers such as Data!A1:F200"},
      "to": {**S, "description": "create: the cell where it starts, e.g. Report!A3. Default: a new sheet with its name"}, "sheet": SHEET,
      "rows": some(S), "columns": some(S), "filters": some(record(["field"], field=S, items=some(S, "Show only these. Default: all"))),
      "values": some(record(["field"], field=S, function=one_of("Sum", "Count", "Average", "Max", "Min", "Product", "CountNumbers", "StdDev", "Var"), name=S,
                            format={**S, "description": "e.g. #,##0"}, show_as=one_of(*SHOW_AS, description="Instead of the value itself"),
                            base_field={**S, "description": "For percent_of, difference, running_total and rank: the field to go along, e.g. Months (Date)"},
                            base_item={**S, "description": "The item to compare with, or (previous), (next). Default: (previous)"})),
      "group": some(record(["field", "by"], field={**S, "description": "A column with real dates"}, by=some(one_of("days", "months", "quarters", "years"))),
                    "Every month with its year: months and years together. In rows or columns put the date column itself, or one part such as Years (Date)"),
      "calculated": some(record(["name", "formula"], name=S, formula={**S, "description": "With columns of the source, e.g. ('Net sales'-Cost)/'Net sales'. Excel adds the columns up first, so ratios are right. '' removes it"}),
                         "Extra columns that the pivot table calculates. Put their name in values to show them"),
      "sort": some(record(["field"], field=S, by={**S, "description": "Name of one of the values, e.g. Net sales. Default: by name"}, descending=B)),
      "layout": one_of("compact", "outline", "tabular"), "style": {**S, "description": "e.g. PivotStyleLight16"}, "total_row": B, "total_column": B,
      "subtotals": B, "repeat_labels": B}, ["action", "name"]),
    ("excel_note", "note", "List, write or delete notes on cells. The list also shows comments with their answers.",
     {"action": one_of("list", "set", "delete"), "sheet": SHEET, "cell": S, "text": S}, ["action"]),
    ("excel_page_setup", "page", "How a sheet prints. Without settings it returns the present ones.",
     {"sheet": SHEET, "orientation": one_of("Portrait", "Landscape"), "paper": one_of("A4", "A3", "A5", "Letter", "Legal"), "print_area": {**S, "description": "'' for all"},
      "title_rows": {**S, "description": "Repeated on every page, e.g. 1:2"}, "title_columns": S, "fit_wide": {**N, "description": "Pages wide"},
      "fit_tall": {**N, "description": "Pages tall, 0 for as many as needed"}, "scale": {**N, "description": "Percent, instead of fit_wide and fit_tall"}, "center": B,
      "header_left": S, "header_center": S, "header_right": S, "footer_left": S, "footer_center": {**S, "description": "&P is the page, &N the number of pages, &D the date"},
      "footer_right": S}, []),
    ("excel_shape", "shape", "Text boxes, pictures and slicers on a sheet: list, add, change or delete them. For charts use excel_chart.",
     {"action": one_of("list", "add_text", "add_picture", "add_slicer", "change", "delete"), "sheet": SHEET, "name": S, "new_name": S,
      "cells": {**S, "description": "Where it goes, e.g. H2:K8. A picture keeps its proportions"}, "text": S,
      "file": {**S, "description": "add_picture: path of an image that the user attached, or that you made in the working folder"},
      "of": {**S, "description": "add_slicer: name of a table or a pivot table"}, "field": S,
      "fill": {**S, "description": "Hex colour, or 'none'"}, "border": {**S, "description": "Hex colour, or 'none'"}, "color": {**COLOR, "description": "Text colour"}, "size": N, "bold": B}, ["action"]),
    ("excel_goal_seek", "goal",
     "Goal Seek: finds the number that one cell needs so that a formula gives a certain result, and fills it in (the user sees the old and the new number). "
     "For questions such as: what must the price be for a margin of 25%? Use this instead of trying numbers yourself.",
     {"sheet": SHEET, "cell": {**S, "description": "The cell with the formula, e.g. D20 or Report!D20"}, "target": {**N, "description": "What it must give. 25% is 0.25"},
      "by_changing": {**S, "description": "The cell that may change, e.g. B3. It holds a number, not a formula"}}, ["cell", "target", "by_changing"]),
    ("excel_what_if", "what_if",
     "What happens to a result when inputs change. table: a what-if table of Excel in the sheet, for one or two inputs with several values each, that keeps following the model. "
     "compare: the results of several cases side by side, nothing changes in the workbook. save, list, show, delete: scenarios that Excel keeps with a sheet; show fills in their values.",
     {"action": one_of("table", "compare", "save", "list", "show", "delete"), "sheet": SHEET,
      "formulas": some(S, "table: the cells with the result, e.g. Model!D20. One when there is across"), "to": {**S, "description": "table: its top left cell, on the sheet of the input cells. The place must be empty"},
      "down": record(["cell", "values"], cell={**S, "description": "table: the input cell that changes from row to row"}, values=some(VALUE)),
      "across": record(["cell", "values"], cell={**S, "description": "table: a second input cell, that changes from column to column"}, values=some(VALUE)),
      "scenarios": some(record([], name=S, cells={"type": "object", "description": "Input cells with their value, e.g. {\"Model!B3\": 120}. Leave out for a saved scenario"}), "compare: the cases"),
      "results": some(S, "compare: the cells with the results"), "name": {**S, "description": "save, show, delete"},
      "cells": {"type": "object", "description": "save: input cells of one sheet with their value"}, "comment": S}, ["action"]),
    ("excel_clean", "clean",
     "Clean columns of a table or a range in one go: text to real numbers, text to real dates, spaces, blanks, splitting. The user sees examples, and one Undo brings all back. Formulas stay. "
     "Use this instead of reading and writing the cells. It says what it could not change, and asks when 1,234 or 01/02/2026 can mean two things: ask the user then, do not guess.",
     {"table": {**S, "description": "Name of an Excel table, instead of range"}, "sheet": SHEET, "range": {**RANGE, "description": "With the header row"},
      "steps": some(record(["do"], do=one_of("trim", "to_number", "to_date", "fill_blanks", "split", description="trim: spaces and hidden characters. fill_blanks: with the value above, or with value"),
                           columns=some(S, "Headers. Default: all columns. split: one"), decimal=one_of(".", ",", description="to_number: the sign before the decimals in these texts"),
                           order=one_of("DMY", "MDY", "YMD", description="to_date: how these texts are written"), format={**S, "description": "to_date: how dates look, e.g. dd/mm/yyyy"},
                           value=VALUE, by={**S, "description": "split: what stands between the parts, e.g. ' - '"}, into=some(S, "split: headers of the new columns, which come at the end")), "In this order")}, ["steps"]),
    ("powerpoint", "slides",
     "Slides in PowerPoint on this computer, from this workbook. look: which presentations are open and their slides, or a picture of one slide. "
     "add: a new slide at the end with a title and a chart, cells or text, or put it on a slide that is there. It returns a picture: check it. "
     "remove: a slide that you added in this chat. What was in the presentation before is never changed, and nothing is saved.",
     {"action": one_of("look", "add", "remove"), "file": {**S, "description": "Name of an open presentation. Default: the one in front"},
      "slide": {**N, "description": "look: a picture of this slide. add: put it on this slide, below its title, instead of on a new one. Only when there is room"},
      "new_presentation": {**B, "description": "add: start a new presentation"}, "title": {**S, "description": "What the reader must remember, e.g. Sales grew 8% in November"},
      "sheet": SHEET, "chart": {**S, "description": "Name of a chart of the workbook"}, "range": {**RANGE, "description": "Cells to show, with their headers"},
      "as": one_of("chart", "table", "picture", description="Default: a chart stays a real chart, linked to the workbook. Cells become a table, or a picture above 15 rows or 8 columns"),
      "text": some(S, "Short lines. Beside the chart or the cells, or alone on the slide"), "id": {**N, "description": "remove: from add"}}, ["action"]),
]
