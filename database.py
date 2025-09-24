import pandas as pd
import pymysql

def fetch_query(query, config):
    conn = None
    try:
        conn = pymysql.connect(**config)
        df = pd.read_sql(query, conn)
        return df
    except pymysql.MySQLError as err:
        print(f"❌ MySQL error: {err}")
        return None
    finally:
        if conn:
            conn.close()
