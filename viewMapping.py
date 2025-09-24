# import zipfile
# import xml.etree.ElementTree as ET
# import re
# import openpyxl

# def get_xdo_to_tag_mapping(xlsx_path):
#     """
#     Loads the XDO_METADATA sheet from the workbook and creates a mapping
#     from the internal XDO field name to the final BI Publisher tag.
    
#     Args:
#         xlsx_path (str): The path to the .xlsx file.
        
#     Returns:
#         dict: A dictionary mapping XDO field names to their tags.
#     """
#     xdo_mapping = {}
#     try:
#         workbook = openpyxl.load_workbook(xlsx_path, data_only=True)
#         if "XDO_METADATA" in workbook.sheetnames:
#             sheet = workbook["XDO_METADATA"]
            
#             # Loop through all rows in the sheet
#             for row in sheet.iter_rows(min_row=1, values_only=True):
#                 if row and row[0] and row[1]:
#                     xdo_field = str(row[0]).strip()
#                     mapping_tag = str(row[1]).strip()
#                     if xdo_field.startswith("XDO_"):
#                         # Clean up the tag to get the actual field name
#                         cleaned_tag = re.sub(r"[<>\?]", "", mapping_tag)
#                         xdo_mapping[xdo_field] = cleaned_tag
#         else:
#             print("Warning: 'XDO_METADATA' sheet not found.")
            
#     except FileNotFoundError:
#         print(f"Error: The file '{xlsx_path}' was not found.")
#     except Exception as e:
#         print(f"An error occurred while reading the XDO_METADATA sheet: {e}")
        
#     return xdo_mapping

# def extract_and_print_mappings(xlsx_path):
#     """
#     Extracts the defined names from workbook.xml and combines them with the
#     mapping from the XDO_METADATA sheet to print the final cell-to-tag mapping.
#     """
    
#     # First, get the mapping from XDO field to the final tag
#     xdo_to_tag_map = get_xdo_to_tag_mapping(xlsx_path)
    
#     try:
#         with zipfile.ZipFile(xlsx_path, 'r') as zip_ref:
#             xml_path = 'xl/workbook.xml'
#             if xml_path in zip_ref.namelist():
#                 content = zip_ref.read(xml_path).decode('utf-8')
                
#                 # Parse the XML content to find the defined names
#                 root = ET.fromstring(content)
#                 ns = {'main': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
#                 defined_names_root = root.find('.//main:definedNames', ns)
                
#                 if defined_names_root is None:
#                     print("Error: The <definedNames> section was not found in the XML.")
#                     return

#                 print(f"--- Complete BI Publisher Mapping from '{xlsx_path}' ---")
                
#                 # Iterate through each <definedName> tag
#                 for name_elem in defined_names_root.findall('main:definedName', ns):
#                     defined_name = name_elem.get('name')
#                     defined_value = name_elem.text

#                     if defined_name and defined_value:
#                         # Extract the cell reference
#                         match = re.search(r"\$([A-Z]+\$[0-9]+)", defined_value)
#                         if match:
#                             cell_ref = match.group(1).replace("$", "")
                            
#                             # Look up the final tag in our mapping
#                             final_tag = xdo_to_tag_map.get(defined_name, "Tag Not Found")
                            
#                             print(f"{cell_ref} : {final_tag}")

#                 print("--------------------------------------------------")

#             else:
#                 print(f"Error: Could not find '{xml_path}' inside the archive.")
#     except FileNotFoundError:
#         print(f"Error: The file '{xlsx_path}' was not found.")
#     except Exception as e:
#         print(f"An unexpected error occurred: {e}")

# if __name__ == "__main__":
#     xlsx_file = "./v2.xlsx"
#     extract_and_print_mappings(xlsx_file)



import zipfile
import xml.etree.ElementTree as ET
import re
import openpyxl

def get_xdo_to_tag_mapping(xlsx_path):
    """
    Loads the XDO_METADATA sheet from the workbook and creates a mapping
    from the internal XDO field name to the final BI Publisher tag.
    
    Args:
        xlsx_path (str): The path to the .xlsx file.
        
    Returns:
        dict: A dictionary mapping XDO field names to their tags.
    """
    xdo_mapping = {}
    try:
        workbook = openpyxl.load_workbook(xlsx_path, data_only=True)
        if "XDO_METADATA" in workbook.sheetnames:
            sheet = workbook["XDO_METADATA"]
            
            # Loop through all rows in the sheet
            for row in sheet.iter_rows(min_row=1, values_only=True):
                if row and row[0] and row[1]:
                    xdo_field = str(row[0]).strip()
                    mapping_tag = str(row[1]).strip()
                    if xdo_field.startswith("XDO_"):
                        # Clean up the tag to get the actual field name
                        cleaned_tag = re.sub(r"[<>\?]", "", mapping_tag)
                        xdo_mapping[xdo_field] = cleaned_tag
        else:
            print("Warning: 'XDO_METADATA' sheet not found.")
            
    except FileNotFoundError:
        print(f"Error: The file '{xlsx_path}' was not found.")
    except Exception as e:
        print(f"An error occurred while reading the XDO_METADATA sheet: {e}")
        
    return xdo_mapping

def extract_and_print_mappings(xlsx_path):
    """
    Extracts the defined names from workbook.xml and combines them with the
    mapping from the XDO_METADATA sheet to print the final cell-to-tag mapping.
    It now also prints the column letter and cell position.
    """
    
    # First, get the mapping from XDO field to the final tag
    xdo_to_tag_map = get_xdo_to_tag_mapping(xlsx_path)
    
    try:
        with zipfile.ZipFile(xlsx_path, 'r') as zip_ref:
            xml_path = 'xl/workbook.xml'
            if xml_path in zip_ref.namelist():
                content = zip_ref.read(xml_path).decode('utf-8')
                
                # Parse the XML content to find the defined names
                root = ET.fromstring(content)
                ns = {'main': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
                defined_names_root = root.find('.//main:definedNames', ns)
                
                if defined_names_root is None:
                    print("Error: The <definedNames> section was not found in the XML.")
                    return

                print(f"--- Complete BI Publisher Mapping from '{xlsx_path}' ---")
                
                # Iterate through each <definedName> tag
                for name_elem in defined_names_root.findall('main:definedName', ns):
                    defined_name = name_elem.get('name')
                    defined_value = name_elem.text

                    if defined_name and defined_value:
                        # Extract the cell reference (e.g., 'Sheet1!$C$9')
                        match = re.search(r"!\$([A-Z]+)\$([0-9]+)", defined_value)
                        
                        if match:
                            # Extract the column letter and row number
                            column_letter = match.group(1)
                            row_number = match.group(2)
                            cell_ref = f"{column_letter}{row_number}"

                            # Look up the final tag in our mapping
                            final_tag = xdo_to_tag_map.get(defined_name, "Tag Not Found")
                            
                            # Print all the requested information
                            print(f"XDO Field: {defined_name:<20} | Column: {column_letter:<5} | Cell Position: {cell_ref:<5} | BI Publisher Tag: {final_tag}")

                print("--------------------------------------------------")

            else:
                print(f"Error: Could not find '{xml_path}' inside the archive.")
    except FileNotFoundError:
        print(f"Error: The file '{xlsx_path}' was not found.")
    except Exception as e:
        print(f"An unexpected error occurred: {e}")

if __name__ == "__main__":
    xlsx_file = "./v2.xlsx"
    extract_and_print_mappings(xlsx_file)







