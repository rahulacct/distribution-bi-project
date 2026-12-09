"""Save the SQL definition of each BigQuery view into the sql/ folder.

This keeps the view logic under version control (Git) instead of only
living inside BigQuery.

Run:  .venv/bin/python export_view_sql.py
"""
from pathlib import Path

from google.cloud import bigquery

PROJECT_ID = "rahul-bi-portfolio"
DATASET = "analytics"
SQL_DIR = Path(__file__).parent / "sql"

client = bigquery.Client(project=PROJECT_ID)

# INFORMATION_SCHEMA.VIEWS has one row per view, with its SQL text.
query = f"""
SELECT table_name, view_definition
FROM `{PROJECT_ID}.{DATASET}.INFORMATION_SCHEMA.VIEWS`
ORDER BY table_name
"""

SQL_DIR.mkdir(exist_ok=True)

for row in client.query(query).result():
    # Add a CREATE OR REPLACE line so the file can be run as-is to rebuild the view.
    sql_text = (
        f"CREATE OR REPLACE VIEW `{PROJECT_ID}.{DATASET}.{row.table_name}` AS\n"
        f"{row.view_definition.strip()}\n"
    )
    out_file = SQL_DIR / f"{row.table_name}.sql"
    out_file.write_text(sql_text)
    print(f"Saved {out_file.name}")
