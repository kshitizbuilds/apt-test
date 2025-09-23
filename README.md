# POC Reporting Integration

## Getting started

POC Reporting Integration is designed to replicate the core functionality of Oracle BI Publisher.
It provides features that allow users to populate templates with data fetched from queries.

## Packages Used

mysql.connector – to connect to a MySQL database.

pandas – for data manipulation and analysis.

openpyxl – for working with Excel files.

cffi – Call C code from Python.

cryptography – Encryption, decryption, and hashing.

dotenv / python-dotenv – Load .env variables.

et_xmlfile – Efficient XML writing (used by openpyxl).

greenlet – Lightweight coroutines.

mysql-connector-python / PyMySQL – Connect to MySQL databases.

numpy – Numerical computations and arrays.

openpyxl – Read/write Excel .xlsx files.

pandas – Data manipulation and analysis.

psycopg2 – Connect to PostgreSQL databases.

pycparser – Parse C code.

python-dateutil – Extended date/time handling.

pytz / tzdata – Timezone support.

six – Python 2/3 compatibility.

SQLAlchemy – ORM and SQL toolkit.

typing_extensions – Extra type hints for Python.

## Cloning the project

```
cd existing_repo
git remote add origin http://git.ycotek.com/cpaxtra/poc-reporting-integration.git
git branch -M main
git push -uf origin main
```

## Database Configuration

## Installation of required dependencies

```
pip install -r requirements.txt
```

## Installation

For this first release, users are required to install the packages listed above. The program is compatible with stable Python versions 3.11.x and 3.12.x.

## Usage

The program uses /src/public/IBD_layout.xls as the template reference for the design.
Upon execution, it generates a new output file in /src/public/query_result_filled.xls, which contains the template populated with data retrieved from the database according to the mapped column headers.

```
python main.py
```
