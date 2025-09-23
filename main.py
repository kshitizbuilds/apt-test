import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string
from openpyxl.styles import Font, Border, Side, Alignment
import os
import pymysql
import zipfile
import xml.etree.ElementTree as ET
import re

def get_mapping(xlsx_path):
    """
    Extracts BI Publisher defined-name mappings from the Excel template.
    Returns a dict: {tag_name_upper: cell_reference}
    """
    xdo_to_tag_map = {}
    tag_to_cell_map = {}

    try:
        # Load workbook
        workbook = load_workbook(xlsx_path, data_only=True)
        
        # Step 1: Get mapping from XDO_METADATA sheet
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
        
        # Step 2: Get mapping from workbook.xml (defined names)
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
                            match = re.search(r"\$([A-Z]+\$[0-9]+)", defined_value)
                            if match:
                                cell_ref = match.group(1).replace("$", "")
                                final_tag = xdo_to_tag_map.get(defined_name, None)
                                if final_tag:
                                    tag_to_cell_map[final_tag.upper()] = cell_ref

    except FileNotFoundError:
        print(f"❌ Error: The file '{xlsx_path}' was not found.")
        return None
    except Exception as e:
        print(f"❌ Error while extracting mapping: {e}")
        return None

    return tag_to_cell_map

def export_mysql_query_to_template():
    """
    Fetches data from MySQL and writes it into the Excel template based on dynamic mapping.
    """
    config = {
        'user': 'root',
        'password': '',
        'host': '127.0.0.1',
        'database': 'xmldatabase'
    }

    query = "SELECT * FROM daily_channel_metrics LIMIT 30;"  # Fetch first 30 rows for demo

    template_path = "./readThisXLSX.xlsx"
    output_path = "./src/output/query_result_filled.xlsx"

    # Standard cell style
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
        column_mapping = get_mapping(template_path)
        if not column_mapping:
            print("❌ Error: No valid mapping found.")
            return

        print("🔹 Mappings found:", list(column_mapping.keys()))

        print(f"🔹 Loading Excel template: {template_path}")
        wb = load_workbook(template_path)
        ws = wb.active
        print(f"✅ Template loaded, active sheet: {ws.title}")

        # Iterate over each column from the query
        for col_name in df.columns:
            mapped_col_name = col_name.upper()
            start_cell = column_mapping.get(mapped_col_name)

            if not start_cell:
                print(f"⚠ Column '{col_name}' has no mapping. Skipping.")
                continue

            start_col = column_index_from_string(''.join(filter(str.isalpha, start_cell)))
            start_row = int(''.join(filter(str.isdigit, start_cell)))
            print(f"🔹 Writing column '{col_name}' starting at {start_cell} (row {start_row}, col {start_col})")

            # Fill values row by row
            for i, value in enumerate(df[col_name], start=start_row):
                cell = ws.cell(row=i, column=start_col, value=value)
                cell.font = Font(size=11)
                cell.border = thin_border
                cell.alignment = Alignment(horizontal='center', vertical='center')
                ws.row_dimensions[i].height = 18

        # Save the output file
        os.makedirs(os.path.dirname(output_path), exist_ok=True)
        wb.save(output_path)
        print(f"✅ Data written and saved to '{output_path}'")

    except pymysql.MySQLError as err:
        print(f"❌ MySQL error: {err}")
    except Exception as e:
        print(f"❌ Unexpected error: {e}")
    finally:
        if conn:
            conn.close()
            print("🔹 MySQL connection closed")

if __name__ == "__main__":
    export_mysql_query_to_template()
