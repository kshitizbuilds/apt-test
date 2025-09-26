from config import DB_CONFIG, TEMPLATE_PATH, OUTPUT_PATH
from mappings import get_mapping
from database import fetch_query
from excel_writer import write_dataframe_to_template

QUERY = "SELECT * FROM sales_reconciliation_data LIMIT 1;"

if __name__ == "__main__":
    df = fetch_query(QUERY, DB_CONFIG)
    if df is not None and not df.empty:
        tag_to_cell_map, bip_to_cell_map = get_mapping(TEMPLATE_PATH)
        if tag_to_cell_map and bip_to_cell_map:
            write_dataframe_to_template(df, TEMPLATE_PATH, OUTPUT_PATH, tag_to_cell_map, bip_to_cell_map)
        else:
            print("❌ No valid mapping found.")
    else:
        print("❌ Query returned no data.")
