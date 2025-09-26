from datetime import datetime


timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")

configList = {
    "output_filename": "formatted-excel-" + timestamp + ".xlsx",
    # "sheets": {
        # "SheetA": {
        #     "defaults": {
        #         "column_width": 15,
        #         "row_height": 158,
        #         "font": {"name": "Calibri", "size": 11, "color": "000000"},
        #         "alignment": {"horizontal": "left", "vertical": "center"},
        #         "number_format": "western",
        #         "apply_to_rows": 200,
        #         "apply_to_cols": 10,
        #     },
        #     "columns": {
        #         "A": {
        #             "width": 65,
        #             "font": {"bold": True, "color": "FFFFFF"},
        #             "fill": {"type": "solid", "color": "4CAF50"},
        #             "alignment": "left",
        #         },
        #         "B": {"width": 95, "alignment": "right"},
        #     },
        #     "rows": {
        #         "1": {
        #             "height": 340,
        #             "font": {"bold": True, "color": "FFFFFF"},
        #             "fill": {"type": "solid", "color": "4CAF50"},
        #             "alignment": "left",
        #         }
        #     },
        #     "cells": {
        #         "A1": {"value": "Product Name", "alignment": "left"},
        #         "B1": {"value": "Revenue", "alignment": "right"},
        #     },
        # },
        # "SheetB": {
        #     "defaults": {
        #         "column_width": 15,
        #         "row_height": 18,
        #         "font": {"name": "Calibri", "size": 11, "color": "000000"},
        #         "alignment": {"horizontal": "left", "vertical": "center"},
        #         "number_format": "western",
        #         "apply_to_rows": 50,
        #         "apply_to_cols": 10,
        #     },
        #     "columns": {
        #         "A": {
        #             "width": 65,
        #             "font": {"bold": True, "color": "FFFFFF"},
        #             "fill": {"type": "solid", "color": "4CAF50"},
        #             "alignment": "left",
        #         },
        #         "B": {"width": 95, "alignment": "right"},
        #     },
        #     "rows": {
        #         "1": {
        #             "height": 34,
        #             "font": {"bold": True, "color": "FFFFFF"},
        #             "fill": {"type": "solid", "color": "4CAF50"},
        #             "alignment": "left",
        #         }
        #     },
        #     "cells": {
        #         "A1": {"value": "Product Name", "alignment": "left"},
        #         "B1": {"value": "Revenue", "alignment": "right"},
        #     },
        # },
        # === a full test sheet that covers many cases (merged cells, formulas, numbers, overrides) ===
        # "testtt i should be empty": {
        #     "defaults": {
        #         "column_width": 12,
        #         "row_height": 24,
        #         "font": {"name": "Arial", "size": 10, "color": "000000"},
        #         "alignment": {"horizontal": "center", "vertical": "center", "wrap_text": False},
        #         "number_format": None,
        #         "apply_to_rows": 40,
        #         "apply_to_cols": 12
        #     },
        #     "columns": {
        #         "A": {"width": 18, "font": {"bold": True, "size": 14}, "fill": {"color": "DDDDDD"}},
        #         "B": {"width": 14, "number_format": "western"},
        #         "C": {"width": 22, "font": {"bold": True}},
        #         "D": {"width": 18}
        #     },
        #     "rows": {
        #         "1": {"height": 36, "font": {"bold": True, "size": 16, "color": "FFFFFF"}, "fill": {"color": "4CAF50"}, "alignment": "left"},
        #         "3": {"height": 28, "fill": {"color": "FFFF99"}, "font": {"italic": True}}
        #     },
        #     "cells": {
        #         "A1": {"value": "Big Title (merged)", "alignment": "left", "font": {"size": 18, "bold": True}, "merge": "A1:C1"},
        #         "A2": {"value": "Row header", "font": {"bold": True}},
        #         "B2": {"value": 1234567.89, "number_format": "western"},
        #         "B3": {"value": 2000},
        #         "B4": {"value": 3000},
        #         "C3": {"formula": "SUM(B3:B4)", "alignment": "right"},
        #         "D5": {"value": "wrapped text example that should wrap", "alignment": {"horizontal": "left", "vertical": "top", "wrap_text": True}, "font": {"size": 10}},
        #         # an explicit merge range example (alternate to specifying "merge" on the top-left)
        #         "E2": {"value": "merged2", "merge": "E2:G2", "font": {"bold": True}}
        #     }
        # }
    # },
}


from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string
from openpyxl.styles import Font, Border, Side, Alignment

from formatter import format_excel

import os
import re

thin_border = Border(
    left=Side(style="thin"),
    right=Side(style="thin"),
    top=Side(style="thin"),
    bottom=Side(style="thin"),
)


def write_dataframe_to_template(
    df, template_path, output_path, tag_to_cell_map, bip_to_cell_map
):
    wb = load_workbook(template_path, data_only=False)

    # Store formulas per sheet+cell
    cell_formulas = {}
    for xdo_field, cell_list in bip_to_cell_map.items():
        for sheet_name, cell_ref in cell_list:
            ws = wb[sheet_name]
            if ws[cell_ref].data_type == "f":  # formula
                cell_formulas[(sheet_name, cell_ref)] = ws[cell_ref].value

    # Track percent columns
    is_percent_column = {}

    for col_name in df.columns:
        mapped_col_name = col_name.upper()
        starts = tag_to_cell_map.get(mapped_col_name)
        if not starts:
            continue

        # Handle multiple sheets
        for sheet_name, start_cell_ref in starts:
            ws = wb[sheet_name]

            start_col = column_index_from_string(
                "".join(filter(str.isalpha, start_cell_ref))
            )
            start_row = int("".join(filter(str.isdigit, start_cell_ref)))
            start_cell = ws[start_cell_ref]

            is_percent_column[col_name] = "%" in start_cell.number_format

            # print("BIP TO CELL MAP LOG")
            # print("BIP TO CELL MAP LOG")
            # print(bip_to_cell_map)
            # print("BIP TO CELL MAP LOG")
            # print("BIP TO CELL MAP LOG")
            # print("========================")
            # print("tag_to_cell_map")
            # print(tag_to_cell_map)
            # print("tag_to_cell_map")
            # print("tag_to_cell_map")

            for i, value in enumerate(df[col_name], start=0):
                target_row = start_row + i
                target_cell = ws.cell(row=target_row, column=start_col)

                # Check if original cell had a formula
                original_formula = cell_formulas.get((sheet_name, start_cell_ref))
                if original_formula:
                    updated_formula = original_formula
                    # Replace all XDO tags with actual refs
                    for bip_tag, ref_list in bip_to_cell_map.items():
                        for bip_sheet, cell_ref in ref_list:
                            cleaned_bip_tag = re.sub(r"[?@]", "", bip_tag)
                            updated_formula = updated_formula.replace(
                                bip_tag, cell_ref
                            ).replace(cleaned_bip_tag, cell_ref)

                    # Adjust row references dynamically
                    def replacer(match):
                        col_part = match.group(1)
                        row_part = match.group(2)
                        if not row_part.startswith("$"):
                            new_row = int(row_part) + i
                            return col_part + str(new_row)
                        return col_part + row_part

                    target_cell.value = re.sub(
                        r"(\$?[A-Z]+)(\$?\d+)",
                        replacer,
                        updated_formula,
                        flags=re.IGNORECASE,
                    )
                else:
                    # Write values (handle % separately)
                    if is_percent_column.get(col_name, False):
                        try:
                            target_cell.value = (
                                float(str(value).strip().rstrip("%")) / 100
                            )
                            target_cell.number_format = "0.00%"
                        except Exception:
                            target_cell.value = value
                    else:
                        target_cell.value = value

                # Apply styles
                target_cell.font = Font(size=11)
                target_cell.border = thin_border
                target_cell.alignment = Alignment(
                    horizontal="center", vertical="center"
                )
                ws.row_dimensions[target_row].height = 18

    # Save file
    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    wb.save(output_path)

    print(f"✅ Data written and saved to '{output_path}'")
    format_excel(output_path, configList)
