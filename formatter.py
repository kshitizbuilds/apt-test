
from datetime import datetime


# Create unique output filename with timestamp
timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")  # e.g., 20250924_162530

configList = {
    "output_filename": "myexcel"+timestamp+".xlsx",
    "sheets": {
        "Ghi": {
            "defaults": {
                "column_width": 15,
                "row_height": 158,
                "font": {"name": "Calibri", "size": 11, "color": "000000"},
                "alignment": {"horizontal": "left", "vertical": "center"},
                "number_format": "western",
                "apply_to_rows": 200,
                "apply_to_cols": 10
            },
            "columns": {
                "A": {"width": 65, "font": {"bold": True, "color": "FFFFFF"},
                      "fill": {"type": "solid", "color": "4CAF50"},
                      "alignment": "left"},
                "B": {"width": 95, "alignment": "right"}
            },
            "rows": {
                "1": {"height": 340, "font": {"bold": True, "color": "FFFFFF"},
                      "fill": {"type": "solid", "color": "4CAF50"},
                      "alignment": "left"}
            },
            "cells": {
                "A1": {"value": "Product Name", "alignment": "left"},
                "B1": {"value": "Revenue", "alignment": "right"},
            }
        },

        "Abc": {
            "defaults": {
                "column_width": 15,
                "row_height": 18,
                "font": {"name": "Calibri", "size": 11, "color": "000000"},
                "alignment": {"horizontal": "left", "vertical": "center"},
                "number_format": "western",
                "apply_to_rows": 50,
                "apply_to_cols": 10
            },
            "columns": {
                "A": {"width": 65, "font": {"bold": True, "color": "FFFFFF"},
                      "fill": {"type": "solid", "color": "4CAF50"},
                      "alignment": "left"},
                "B": {"width": 95, "alignment": "right"}
            },
            "rows": {
                "1": {"height": 34, "font": {"bold": True, "color": "FFFFFF"},
                      "fill": {"type": "solid", "color": "4CAF50"},
                      "alignment": "left"}
            },
            "cells": {
                "A1": {"value": "Product Name", "alignment": "left"},
                "B1": {"value": "Revenue", "alignment": "right"},
            }
        },

        # === a full test sheet that covers many cases (merged cells, formulas, numbers, overrides) ===
        "AllTests": {
            "defaults": {
                "column_width": 12,
                "row_height": 24,
                "font": {"name": "Arial", "size": 10, "color": "000000"},
                "alignment": {"horizontal": "center", "vertical": "center", "wrap_text": False},
                "number_format": None,
                "apply_to_rows": 40,
                "apply_to_cols": 12
            },
            "columns": {
                "A": {"width": 18, "font": {"bold": True, "size": 14}, "fill": {"color": "DDDDDD"}},
                "B": {"width": 14, "number_format": "western"},
                "C": {"width": 22, "font": {"bold": True}},
                "D": {"width": 18}
            },
            "rows": {
                "1": {"height": 36, "font": {"bold": True, "size": 16, "color": "FFFFFF"}, "fill": {"color": "4CAF50"}, "alignment": "left"},
                "3": {"height": 28, "fill": {"color": "FFFF99"}, "font": {"italic": True}}
            },
            "cells": {
                "A1": {"value": "Big Title (merged)", "alignment": "left", "font": {"size": 18, "bold": True}, "merge": "A1:C1"},
                "A2": {"value": "Row header", "font": {"bold": True}},
                "B2": {"value": 1234567.89, "number_format": "western"},
                "B3": {"value": 2000},
                "B4": {"value": 3000},
                "C3": {"formula": "SUM(B3:B4)", "alignment": "right"},
                "D5": {"value": "wrapped text example that should wrap", "alignment": {"horizontal": "left", "vertical": "top", "wrap_text": True}, "font": {"size": 10}},
                # an explicit merge range example (alternate to specifying "merge" on the top-left)
                "E2": {"value": "merged2", "merge": "E2:G2", "font": {"bold": True}}
            }
        }
    }
}



# excel_formatter.py
import re
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter, column_index_from_string
from openpyxl.utils.cell import coordinate_from_string
from openpyxl.cell.cell import MergedCell


# ---------------------------
# Helper functions
# ---------------------------
def norm_color(color):
    """Normalize color like 'ffffff' or '#ffffff' to ARGB 'FFFFFFFF' or 'FFRRGGBB'."""
    if not color:
        return None
    s = str(color).lstrip("#").upper()
    if len(s) == 6:
        return "FF" + s
    if len(s) == 8:
        return s
    return s

def parse_cell_ref(cell_ref):
    """Return (col_idx, row_idx) for a cell ref like 'B12'."""
    col_letter, row = coordinate_from_string(cell_ref)
    return column_index_from_string(col_letter), int(row)

def get_master_cell(ws, coord):
    """
    Return the real writable top-left cell for coord.
    If coord is part of a merged range and not the top-left, return the top-left cell.
    """
    cell = ws[coord]
    if not isinstance(cell, MergedCell):
        return cell
    for m in ws.merged_cells.ranges:
        if coord in m:
            start_cell = ws.cell(row=m.min_row, column=m.min_col)
            return start_cell
    return cell

def apply_font(cell, font_conf, default_font_props):
    if font_conf is None:
        font_conf = {}
    cell.font = Font(
        name=font_conf.get("name", default_font_props["name"]),
        size=font_conf.get("size", default_font_props["size"]),
        bold=font_conf.get("bold", False),
        italic=font_conf.get("italic", False),
        color=norm_color(font_conf.get("color", default_font_props["color"]))
    )

def apply_fill(cell, fill_conf):
    if not fill_conf:
        return
    cell.fill = PatternFill(
        fill_type=fill_conf.get("type", "solid"),
        start_color=norm_color(fill_conf.get("color", "FFFFFF"))
    )

def apply_alignment(cell, align_conf, default_align):
    if not align_conf:
        cell.alignment = Alignment(
            horizontal=default_align.get("horizontal"),
            vertical=default_align.get("vertical"),
            wrap_text=default_align.get("wrap_text", False)
        )
        return

    if isinstance(align_conf, str):
        cell.alignment = Alignment(horizontal=align_conf, vertical=default_align.get("vertical"))
    elif isinstance(align_conf, dict):
        cell.alignment = Alignment(
            horizontal=align_conf.get("horizontal", default_align.get("horizontal")),
            vertical=align_conf.get("vertical", default_align.get("vertical")),
            wrap_text=align_conf.get("wrap_text", default_align.get("wrap_text", False))
        )
    else:
        cell.alignment = Alignment(horizontal=default_align.get("horizontal"), vertical=default_align.get("vertical"))

def apply_number_format(cell, nf_conf):
    if not nf_conf:
        return
    if nf_conf == "western":
        cell.number_format = "#,##0.##"
    else:
        cell.number_format = nf_conf


def format_excel(template_path: str, configList: dict):


    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    output_filename = configList.get("output_filename", f"myexcel_{timestamp}.xlsx")

    # Try to load workbook
    try:
        wb = load_workbook(template_path)
        print(f"Loaded template: {template_path}")
    except FileNotFoundError:
        wb = Workbook()
        print("Created new workbook")

    MAX_AUTO_ROWS = 2000
    MAX_AUTO_COLS = 200

    for sheet_name, sheet_conf in configList.get("sheets", {}).items():
        if sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
        else:
            ws = wb.create_sheet(sheet_name)

        if "Sheet" in wb.sheetnames and len(wb.sheetnames) > 1:
            try:
                del wb["Sheet"]
            except Exception:
                pass

        defaults = sheet_conf.get("defaults", {}) or {}
        default_font_props = {
            "name": defaults.get("font", {}).get("name", "Calibri"),
            "size": defaults.get("font", {}).get("size", 11),
            "color": defaults.get("font", {}).get("color", "000000")
        }
        default_alignment = defaults.get("alignment", {"horizontal": "left", "vertical": "center"})
        default_row_height = defaults.get("row_height", 18)
        default_col_width = defaults.get("column_width", 15)

        rows_from_conf = set()
        cols_from_conf = set()

        for r in sheet_conf.get("rows", {}).keys():
            try:
                rows_from_conf.add(int(r))
            except Exception:
                pass

        for c in sheet_conf.get("columns", {}).keys():
            try:
                cols_from_conf.add(column_index_from_string(c))
            except Exception:
                pass

        for cel in sheet_conf.get("cells", {}).keys():
            try:
                cidx, ridx = parse_cell_ref(cel)
                cols_from_conf.add(cidx)
                rows_from_conf.add(ridx)
            except Exception:
                pass

        max_row_needed = max([ws.max_row or 0] + list(rows_from_conf) + [defaults.get("apply_to_rows", 100)])
        max_col_needed = max([ws.max_column or 0] + list(cols_from_conf) + [defaults.get("apply_to_cols", 10)])

        max_row_needed = min(max_row_needed, MAX_AUTO_ROWS) if max_row_needed > 0 else 100
        max_col_needed = min(max_col_needed, MAX_AUTO_COLS) if max_col_needed > 0 else 10

        # Defaults
        for col_idx in range(1, max_col_needed + 1):
            col_letter = get_column_letter(col_idx)
            ws.column_dimensions[col_letter].width = default_col_width
        for r in range(1, max_row_needed + 1):
            ws.row_dimensions[r].height = default_row_height

        # Columns
        for col_letter, col_conf in sheet_conf.get("columns", {}).items():
            try:
                ws.column_dimensions[col_letter].width = col_conf.get("width", default_col_width)
            except Exception:
                pass
            for r in range(1, max_row_needed + 1):
                cell = ws[f"{col_letter}{r}"]
                apply_font(cell, col_conf.get("font"), default_font_props)
                apply_fill(cell, col_conf.get("fill"))
                apply_alignment(cell, col_conf.get("alignment"), default_alignment)
                apply_number_format(cell, col_conf.get("number_format") or defaults.get("number_format"))

        # Rows
        for row_key, row_conf in sheet_conf.get("rows", {}).items():
            try:
                rnum = int(row_key)
            except Exception:
                continue
            ws.row_dimensions[rnum].height = row_conf.get("height", default_row_height)
            for c in range(1, max_col_needed + 1):
                cell = ws.cell(row=rnum, column=c)
                apply_font(cell, row_conf.get("font"), default_font_props)
                apply_fill(cell, row_conf.get("fill"))
                apply_alignment(cell, row_conf.get("alignment"), default_alignment)
                apply_number_format(cell, row_conf.get("number_format") or defaults.get("number_format"))

        # Cells
        for cell_ref, cell_conf in sheet_conf.get("cells", {}).items():
            try:
                merge_range = cell_conf.get("merge")
                if merge_range and isinstance(merge_range, str):
                    try:
                        ws.merge_cells(merge_range)
                    except Exception:
                        pass

                master_cell = get_master_cell(ws, cell_ref)
                if "formula" in cell_conf:
                    formula = cell_conf.get("formula")
                    if isinstance(formula, str) and not formula.startswith("="):
                        master_cell.value = "=" + formula
                    else:
                        master_cell.value = formula
                elif "value" in cell_conf:
                    master_cell.value = cell_conf.get("value")

                apply_font(master_cell, cell_conf.get("font"), default_font_props)
                apply_fill(master_cell, cell_conf.get("fill"))
                apply_alignment(master_cell, cell_conf.get("alignment"), default_alignment)
                apply_number_format(master_cell, cell_conf.get("number_format") or defaults.get("number_format"))
            except Exception as e:
                print(f"Warning applying cell {cell_ref} on sheet {sheet_name}: {e}")

    wb.save(output_filename)
    print(f"Saved {output_filename}")
    return output_filename


# format_excel("./formatter/template.xlsx",configList)