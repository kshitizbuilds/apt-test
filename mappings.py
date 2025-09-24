import re
import zipfile
import xml.etree.ElementTree as ET
from openpyxl import load_workbook

def get_xdo_to_tag_map(workbook):
    xdo_to_tag_map = {}
    if "XDO_METADATA" in workbook.sheetnames:
        sheet = workbook["XDO_METADATA"]
        for row in sheet.iter_rows(min_row=1, values_only=True):
            if row and row[0] and row[1]:
                xdo_field = str(row[0]).strip()
                mapping_tag = str(row[1]).strip()
                if xdo_field.startswith("XDO_"):
                    cleaned_tag = re.sub(r"[<>\?]", "", mapping_tag)
                    xdo_to_tag_map[xdo_field] = cleaned_tag
    return xdo_to_tag_map

def get_defined_names_mapping(xlsx_path, xdo_to_tag_map):
    tag_to_cell_map = {}
    bip_to_cell_map = {}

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
                        # Match sheet name + cell reference
                        match = re.search(r"'?(.*?)'?!\$([A-Z]+\$[0-9]+)", defined_value)
                        if match:
                            sheet_name = match.group(1)
                            cell_ref = match.group(2).replace("$", "")
                            
                            final_tag = xdo_to_tag_map.get(defined_name, None)
                            if final_tag:
                                tag_to_cell_map[final_tag.upper()] = cell_ref
                            
                            # Store sheet name + cell reference
                            bip_to_cell_map[defined_name] = (sheet_name, cell_ref)
                            print(defined_value)
    return tag_to_cell_map, bip_to_cell_map


def get_mapping(xlsx_path):
    try:
        workbook = load_workbook(xlsx_path, data_only=False)
        xdo_to_tag_map = get_xdo_to_tag_map(workbook)
        tag_to_cell_map, bip_to_cell_map = get_defined_names_mapping(xlsx_path, xdo_to_tag_map)
        return tag_to_cell_map, bip_to_cell_map
    except FileNotFoundError:
        print(f"❌ Error: File '{xlsx_path}' not found.")
    except Exception as e:
        print(f"❌ Error extracting mapping: {e}")
    return {}, {}
