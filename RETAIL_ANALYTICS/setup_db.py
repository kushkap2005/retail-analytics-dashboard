"""
setup_db.py
───────────
Loads all CSV files into a local SQLite database so you can run
the queries in kpi_queries.sql directly.

Usage:
    python setup_db.py

Then open the DB in DB Browser for SQLite, DBeaver, or run:
    sqlite3 retail_analytics.db < kpi_queries.sql
"""

import sqlite3
import pandas as pd
import os

DB_PATH = "retail_analytics.db"
DATA_DIR = "data"

tables = {
    "sales_data":     "sales_data.csv",
    "inventory_data": "inventory_data.csv",
    "category_kpi":   "category_kpi.csv",
    "monthly_trend":  "monthly_trend.csv",
    "channel_kpi":    "channel_kpi.csv",
}

conn = sqlite3.connect(DB_PATH)
for table_name, csv_file in tables.items():
    path = os.path.join(DATA_DIR, csv_file)
    df = pd.read_csv(path)
    df.to_sql(table_name, conn, if_exists="replace", index=False)
    print(f"  Loaded {table_name}: {len(df):,} rows")

conn.close()
print(f"\nDatabase saved: {DB_PATH}")
print("Run queries with:  sqlite3 retail_analytics.db < kpi_queries.sql")
