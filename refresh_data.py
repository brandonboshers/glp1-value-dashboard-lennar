"""Pre-populate CSV cache files by querying Vertica."""
import sys
import os
sys.path.append(os.path.expanduser("~/Documents/dev/automation"))

from pathlib import Path
import pandas as pd
from db_connect import get_connection

SQL_DIR = Path(__file__).resolve().parent / "sql"
DATA_DIR = Path(__file__).resolve().parent / "data"
DATA_DIR.mkdir(exist_ok=True)

PARAMS = {
    "CUSTOMERID": "ER_LENNAR",
    "INDEX_START": "2022-01-01",
    "INDEX_END": "2025-07-01",
    "PSEUDO_INDEX": "2023-10-01",
}

FILES = [
    ("01_glp1_cohort.sql", "cohort_ER_LENNAR.csv"),
    ("03_claims_prepost.sql", "claims_ER_LENNAR.csv"),
    ("04_control_claims.sql", "control_ER_LENNAR.csv"),
    ("05_biometrics.sql", "biometrics_ER_LENNAR.csv"),
    ("06_engagement.sql", "engagement_ER_LENNAR.csv"),
    ("07_control_biometrics.sql", "control_biometrics_ER_LENNAR.csv"),
]

for sql_file, csv_name in FILES:
    print(f"Running {sql_file}...", flush=True)
    sql = (SQL_DIR / sql_file).read_text()
    for k, v in PARAMS.items():
        sql = sql.replace(f"{{{k}}}", v)
    with get_connection() as conn:
        df = pd.read_sql(sql, conn)
    df.to_csv(DATA_DIR / csv_name, index=False)
    print(f"  Saved {len(df)} rows to {csv_name}")

print("\nDone! CSV files ready.")
