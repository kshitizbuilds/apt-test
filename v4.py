import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string
from openpyxl.styles import Font, Border, Side, Alignment
import os
import pymysql
import zipfile
import xml.etree.ElementTree as ET
import re
from dotenv import load_dotenv
load_dotenv()

def get_mapping(xlsx_path):

    xdo_to_tag_map = {}
    tag_to_cell_map = {}
    bip_to_cell_map = {} 

    try:
     
        workbook = load_workbook(xlsx_path, data_only=False)
        
        # Step 1: Get mapping from XDO_METADATA sheet (1st level mapping extraction example: XDO_?XDO_FIELD4? -> C10 from excel file itself)
        if "XDO_METADATA" in workbook.sheetnames:
            sheet = workbook["XDO_METADATA"]
            for row in sheet.iter_rows(min_row=1, values_only=True):
                if row and row[0] and row[1]:
                    xdo_field = str(row[0]).strip()
                    mapping_tag = str(row[1]).strip()
                    if xdo_field.startswith("XDO_"):
                        cleaned_tag = re.sub(r"[<>\?]", "", mapping_tag)
                        xdo_to_tag_map[xdo_field] = cleaned_tag
        else:
            print("⚠ Warning: 'XDO_METADATA' sheet not found.")
        
        # Step 2: Get mapping from workbook.xml (defined names) Example: XDO_?XDO_FIELD4? -> DLY_RTL_VAR (second level mapping extraction)
        with zipfile.ZipFile(xlsx_path, 'r') as zip_ref:
            xml_path = 'xl/workbook.xml'
            if xml_path in zip_ref.namelist():
                content = zip_ref.read(xml_path).decode('utf-8')
                root = ET.fromstring(content)
                ns = {'main': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
                defined_names_root = root.find('.//main:definedNames', ns)
                
                if defined_names_root:
                    for name_elem in defined_names_root.findall('main:definedName', ns):
                        defined_name = name_elem.get('name')
                        defined_value = name_elem.text
                        if defined_name and defined_value:
                            match = re.search(r"!\$([A-Z]+\$[0-9]+)", defined_value)
                            if match:
                                cell_ref = match.group(1).replace("$", "")
                                final_tag = xdo_to_tag_map.get(defined_name, None)
                                if final_tag:
                                    tag_to_cell_map[final_tag.upper()] = cell_ref
                                # Also map the XDO field name to the cell reference
                                bip_to_cell_map[defined_name] = cell_ref

    except FileNotFoundError:
        print(f"❌ Error: The file '{xlsx_path}' was not found.")
        return None, None
    except Exception as e:
        print(f"❌ Error while extracting mapping: {e}")
        return None, None

    return tag_to_cell_map, bip_to_cell_map


# ---------------------------------------------------------------------------------------------------------
# ---------------------------------------------------------------------------------------------------------



def export_mysql_query_to_template():
    
    config = {
    'user': os.getenv("USER"),
    'password': os.getenv("PASSWORD"),
    'host': os.getenv("HOST"),
    'database': os.getenv("DBNAME")
    }

    query = "SELECT * FROM daily_channel_metrics LIMIT 30;"

    template_path = "./own-formula-test-template.xlsx"
    output_path = "./src/output/v2formulacopiedresult.xlsx"

    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )

    conn = None
    try:
        print("🔹 Connecting to MySQL...")
        conn = pymysql.connect(**config)
        print("✅ Connected to MySQL")

        print("🔹 Executing query...")
        df = pd.read_sql(query, conn)
        print(f"✅ Query executed. {len(df)} rows fetched.")

        if not os.path.exists(template_path):
            print(f"❌ Error: Template file '{template_path}' not found.")
            return

        print("🔹 Extracting dynamic mappings from template...")
        tag_to_cell_map, bip_to_cell_map = get_mapping(template_path)
        if not tag_to_cell_map or not bip_to_cell_map:
            print("❌ Error: No valid mapping found.")
            return

        print("🔹 Mappings found:", list(tag_to_cell_map.keys()))

        print(f"🔹 Loading Excel template: {template_path}")
        wb = load_workbook(template_path, data_only=False)
        ws = wb.active
        print(f"✅ Template loaded, active sheet: {ws.title}")

        # Get initial formulas with their raw XDO tags
        cell_formulas = {}
        for xdo_field, cell_ref in bip_to_cell_map.items():
            start_cell = ws[cell_ref]
            if start_cell.value and start_cell.data_type == 'f':
                cell_formulas[xdo_field] = start_cell.value
        
        # Dictionary to track which columns should be formatted with a percentage
        is_percent_column = {}
        print("---")

        # Iterate over each column from the query
        for col_name in df.columns:
            mapped_col_name = col_name.upper()
            start_cell_ref = tag_to_cell_map.get(mapped_col_name)

            if not start_cell_ref:
                print(f"⚠ Column '{col_name}' has no mapping. Skipping.")
                continue

            start_col = column_index_from_string(''.join(filter(str.isalpha, start_cell_ref)))
            start_row = int(''.join(filter(str.isdigit, start_cell_ref)))
            
            # Get the starting cell object from the workbook
            start_cell = ws[start_cell_ref]

            # Check if the cell's number format indicates a percentage
            if '%' in start_cell.number_format:
                is_percent_column[col_name] = True
                print(f"✅ The starting cell {start_cell_ref} for column '{col_name}' has percentage formatting.")
            else:
                is_percent_column[col_name] = False
                print(f"❌ The starting cell {start_cell_ref} for column '{col_name}' does not have percentage formatting.")

            for i, value in enumerate(df[col_name].to_list(), start=0):
                target_row = start_row + i
                target_cell = ws.cell(row=target_row, column=start_col)
                
                print(f"Writing value '{value}' to cell {target_cell.coordinate}")
                
                # Check for a formula and copy it to subsequent rows
                if mapped_col_name in tag_to_cell_map and bip_to_cell_map:
                    original_formula = cell_formulas.get(
                        next((k for k, v in bip_to_cell_map.items() if v == start_cell_ref), None)
                    )

                    if original_formula:
                        # Replace all BI Publisher tags with their cell references
                        updated_formula = original_formula
                        for bip_tag, cell_ref in bip_to_cell_map.items():
                            cleaned_bip_tag = re.sub(r"[?@]", "", bip_tag)
                            updated_formula = updated_formula.replace(bip_tag, cell_ref).replace(cleaned_bip_tag, cell_ref)
                        
                        # Adjust the row numbers in the updated formula
                        def replacer(match):
                            col_part = match.group(1)
                            row_part = match.group(2)
                            if not row_part.startswith('$'):
                                new_row = int(row_part) + i
                                return col_part + str(new_row)
                            return col_part + row_part

                        final_formula = re.sub(r'(\$?[A-Z]+)(\$?\d+)', replacer, updated_formula, flags=re.IGNORECASE)
                        target_cell.value = final_formula
                        # print(f"Applying formula to cell {target_cell.coordinate}: {final_formula}")
                    else:
                        # if No formula is foundd, just write the data value
                        if is_percent_column.get(col_name, False):
                            # Converrt to a number so Excel can apply the percentage format
                            try:
                                target_cell.value = float(str(value).strip().rstrip('%')) / 100
                                target_cell.number_format = '0.00%'
                            except (ValueError, TypeError):
                                target_cell.value = value
                        else:
                            target_cell.value = value
                else:
                    if is_percent_column.get(col_name, False):
                        # Converting to a number so Excel can apply the percentage format
                        try:
                            target_cell.value = float(str(value).strip().rstrip('%')) / 100
                            target_cell.number_format = '0.00%'
                        except (ValueError, TypeError):
                            target_cell.value = value
                    else:
                        target_cell.value = value
                
                # Apply styles for those cells  like all cells
                target_cell.font = Font(size=11)
                target_cell.border = thin_border
                target_cell.alignment = Alignment(horizontal='center', vertical='center')
                ws.row_dimensions[target_row].height = 18

        # Save the output file in configured path
        os.makedirs(os.path.dirname(output_path), exist_ok=True)
        wb.save(output_path)
        print("---")
        print(f"✅ Data written and saved to '{output_path}'")
        print("Note: The calculated values will appear when you open the Excel file. The script does not evaluate formulas.")

    except pymysql.MySQLError as err:
        print(f"❌ MySQL error: {err}")
    except Exception as e:
        print(f"❌ Unexpected error: {e}")
    finally:
        if conn:
            conn.close()
            print("🔹 MySQL connection closed")


# ---------------------------------------------------------------------------------------------------------
# ---------------------------------------------------------------------------------------------------------


if __name__ == "__main__":
    export_mysql_query_to_template()
