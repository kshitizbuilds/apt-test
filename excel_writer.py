from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string
from openpyxl.styles import Font, Border, Side, Alignment
import os
import re

thin_border = Border(
    left=Side(style='thin'),
    right=Side(style='thin'),
    top=Side(style='thin'),
    bottom=Side(style='thin')
)

def write_dataframe_to_template(df, template_path, output_path, tag_to_cell_map, bip_to_cell_map):
    wb = load_workbook(template_path, data_only=False)

    # Store formulas per sheet + cell
    cell_formulas = {}
    for xdo_field, (sheet_name, cell_ref) in bip_to_cell_map.items():
        ws = wb[sheet_name]
        if ws[cell_ref].data_type == 'f':
            cell_formulas[xdo_field] = ws[cell_ref].value

    is_percent_column = {}
    for col_name in df.columns:
        mapped_col_name = col_name.upper()
        start_cell_ref = tag_to_cell_map.get(mapped_col_name)
        if not start_cell_ref:
            continue

        start_col = column_index_from_string(''.join(filter(str.isalpha, start_cell_ref)))
        start_row = int(''.join(filter(str.isdigit, start_cell_ref)))
        # Determine sheet for this column
        # Find first bip_tag that matches this column's mapping
        sheet_name = None
        for bip_tag, (bip_sheet, bip_cell) in bip_to_cell_map.items():
            if bip_cell == start_cell_ref:
                sheet_name = bip_sheet
                break
        if sheet_name is None:
            sheet_name = wb.active.title  # fallback

        ws = wb[sheet_name]
        start_cell = ws[start_cell_ref]
        is_percent_column[col_name] = '%' in start_cell.number_format

        for i, value in enumerate(df[col_name], start=0):
            target_row = start_row + i
            target_cell = ws.cell(row=target_row, column=start_col)

            # Handle formulas
            original_formula = cell_formulas.get(
                next((k for k, v in bip_to_cell_map.items() if v[1] == start_cell_ref), None)
            )
            if original_formula:
                updated_formula = original_formula
                for bip_tag, (bip_sheet, cell_ref) in bip_to_cell_map.items():
                    cleaned_bip_tag = re.sub(r"[?@]", "", bip_tag)
                    updated_formula = updated_formula.replace(bip_tag, cell_ref).replace(cleaned_bip_tag, cell_ref)

                def replacer(match):
                    col_part = match.group(1)
                    row_part = match.group(2)
                    if not row_part.startswith('$'):
                        new_row = int(row_part) + i
                        return col_part + str(new_row)
                    return col_part + row_part

                target_cell.value = re.sub(r'(\$?[A-Z]+)(\$?\d+)', replacer, updated_formula, flags=re.IGNORECASE)
            else:
                # Write values
                if is_percent_column.get(col_name, False):
                    try:
                        target_cell.value = float(str(value).strip().rstrip('%')) / 100
                        target_cell.number_format = '0.00%'
                    except:
                        target_cell.value = value
                else:
                    target_cell.value = value

            # Apply styles
            target_cell.font = Font(size=11)
            target_cell.border = thin_border
            target_cell.alignment = Alignment(horizontal='center', vertical='center')
            ws.row_dimensions[target_row].height = 18

    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    wb.save(output_path)
    print(f"✅ Data written and saved to '{output_path}'")
