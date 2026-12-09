"""Quick check that Python can reach BigQuery with your Google login.

Run:  .venv/bin/python test_connection.py
"""
from google.cloud import bigquery

PROJECT_ID = "rahul-bi-portfolio"

# The client picks up the credentials created by
# "gcloud auth application-default login" automatically.
client = bigquery.Client(project=PROJECT_ID)

# Small query: count the rows in the base view.
sql = """
SELECT COUNT(*) AS row_count
FROM `rahul-bi-portfolio.analytics.vw_order_items_enriched`
"""

df = client.query(sql).to_dataframe()
print("Connection OK. Result:")
print(df.to_string(index=False))
