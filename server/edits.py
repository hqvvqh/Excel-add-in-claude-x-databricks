"""Claude's tools for everything around the cells: sheets, rows, sorting, rules, pivot tables, shapes. The page carries them out (pane/edit.js).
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
     "Create, read, change, refresh or delete a pivot table. rows, columns, filters and values each replace what was there; leave one out to keep it.",
     {"action": one_of("create", "read", "change", "refresh", "delete"), "name": S,
      "source": {**S, "description": "Table name, or a range with headers such as Data!A1:F200"},
      "to": {**S, "description": "create: the cell where it starts, e.g. Report!A3. Default: a new sheet with its name"}, "sheet": SHEET,
      "rows": some(S), "columns": some(S), "filters": some(record(["field"], field=S, items=some(S, "Show only these. Default: all"))),
      "values": some(record(["field"], field=S, function=one_of("Sum", "Count", "Average", "Max", "Min", "Product", "CountNumbers", "StdDev", "Var"), name=S,
                            format={**S, "description": "e.g. #,##0"})),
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
