import os
from dotenv import load_dotenv
from datetime import datetime

load_dotenv()

DB_CONFIG = {
    "user": os.getenv("USER"),
    "password": os.getenv("PASSWORD"),
    "host": os.getenv("HOST"),
    "database": os.getenv("DBNAME")
}

TEMPLATE_PATH = "./v2-multi-sheet.xlsx"

# Create unique output filename with timestamp
timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")  # e.g., 20250924_162530
OUTPUT_PATH = f"./src/output/template_{timestamp}.xlsx"
