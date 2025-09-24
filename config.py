import os
from dotenv import load_dotenv

load_dotenv()

DB_CONFIG = {
    "user": os.getenv("USER"),
    "password": os.getenv("PASSWORD"),
    "host": os.getenv("HOST"),
    "database": os.getenv("DBNAME")
}

TEMPLATE_PATH = "./own-formula-test-template.xlsx"
OUTPUT_PATH = "./src/output/v2formulacopiedresult.xlsx"
