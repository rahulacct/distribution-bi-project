"""Distribution Operations, Inventory and Margin Reporting.

Pulls BigQuery views, runs data quality checks and reconciliations, writes a
formatted Excel report, and records the run in a log and a status file.

Data is SIMULATED, from Google's public thelook_ecommerce dataset.

Run:            .venv/bin/python report.py
Demo failure:   .venv/bin/python report.py --simulate-failure
"""
import argparse
import csv
import sys
from datetime import datetime, timedelta, timezone
from pathlib import Path
from zoneinfo import ZoneInfo

import pandas as pd
from google.cloud import bigquery
from openpyxl import load_workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

# ---------------------------------------------------------------------------
# Settings
# ---------------------------------------------------------------------------
PROJECT_ID = "rahul-bi-portfolio"
DATASET = "analytics"
PROJECT_DIR = Path(__file__).parent
# Excel files go to OneDrive, so Power BI and Power Automate can read them
OUTPUT_DIR = (Path.home() / "Library" / "CloudStorage"
              / "OneDrive-VirginiaCommonwealthUniversity" / "distribution-bi-project")
REPORT_FILE = OUTPUT_DIR / "distribution_report.xlsx"
STATUS_FILE = OUTPUT_DIR / "refresh_status.xlsx"
RUN_LOG = PROJECT_DIR / "logs" / "run_log.csv"

BASE_VIEW = "vw_order_items_enriched"
RAW_TABLE = "bigquery-public-data.thelook_ecommerce.order_items"

# Views exported to Excel: view name -> Excel table name (no spaces allowed)
VIEWS = {
    "vw_dc_monthly_kpis": "DCMonthlyKPIs",
    "vw_inventory_aging": "InventoryAging",
    "vw_product_margin": "ProductMargin",
}

# Columns that must never be empty, per exported view
KEY_COLUMNS = {
    "vw_dc_monthly_kpis": ["dc_name", "order_month"],
    "vw_inventory_aging": ["dc_name"],
    "vw_product_margin": ["dc_name"],
}

# Run timestamps are written in US Eastern time, e.g. "2026-12-09 20:50:15 ET"
EASTERN = ZoneInfo("America/New_York")

MAX_DATA_AGE = timedelta(days=2)  # latest order must be newer than this

# Excel number formats, chosen by column name
MONEY_COLS = {"net_revenue", "net_gross_margin", "prev_month_revenue",
              "revenue", "cost", "gross_margin", "inventory_value_at_cost"}
PERCENT_COLS = {"return_rate", "cancel_rate", "margin_pct", "mom_growth",
                "share_of_dc_margin"}
DECIMAL_COLS = {"avg_hours_to_ship", "avg_hours_to_deliver"}
COUNT_COLS = {"orders", "items", "units_sold", "units_received", "units_on_hand"}
DATE_COLS = {"order_month"}

# Columns of the run log and the RefreshStatus table (same for both)
STATUS_COLUMNS = [
    "run_timestamp", "status",
    "rows_order_items_enriched", "rows_dc_monthly_kpis",
    "rows_inventory_aging", "rows_product_margin",
    "checks_passed", "checks_failed", "reconciliation_result", "error_message",
]


# ---------------------------------------------------------------------------
# 1. Pull data from BigQuery
# ---------------------------------------------------------------------------
def get_base_view_stats(client):
    """Get base view stats and raw table counts in ONE query.

    The views filter out future-dated orders using CURRENT_TIMESTAMP().
    BigQuery uses a single CURRENT_TIMESTAMP() value for the whole query,
    so all of these numbers describe the same moment and can be compared.
    """
    sql = f"""
    WITH raw AS (
      SELECT
        COUNT(*)                                    AS raw_rows,
        COUNTIF(created_at > CURRENT_TIMESTAMP())   AS future_rows
      FROM `{RAW_TABLE}`
    ),
    base AS (
      SELECT
        COUNT(*)                                    AS view_rows,
        COUNTIF(dc_name IS NULL)                    AS null_dc_name,
        COUNTIF(order_month IS NULL)                AS null_order_month,
        MAX(created_at)                             AS latest_order
      FROM `{PROJECT_ID}.{DATASET}.{BASE_VIEW}`
    )
    SELECT * FROM raw CROSS JOIN base
    """
    row = list(client.query(sql).result())[0]
    stats = dict(row.items())
    print(f"Base view {BASE_VIEW}: {stats['view_rows']:,} rows")
    return stats


def pull_views(client):
    """Pull each exported view, plus BigQuery's own control totals.

    COUNT(*) OVER () and SUM(net_revenue) OVER () are calculated by BigQuery
    in the same query as the data, so they are the "source of truth" that
    the Excel file is checked against later.
    Returns (data, controls): data = {view: DataFrame},
    controls = {view: {"rows": n, "net_revenue": total or None}}.
    """
    data, controls = {}, {}
    for view in VIEWS:
        extra = ", SUM(net_revenue) OVER () AS _bq_net_revenue" \
            if view == "vw_dc_monthly_kpis" else ""
        sql = f"""
        SELECT *, COUNT(*) OVER () AS _bq_rows {extra}
        FROM `{PROJECT_ID}.{DATASET}.{view}`
        """
        # create_bqstorage_client=False: use the standard download method
        df = client.query(sql).to_dataframe(create_bqstorage_client=False)

        controls[view] = {
            "rows": int(df["_bq_rows"].iloc[0]) if len(df) else 0,
            "net_revenue": float(df["_bq_net_revenue"].iloc[0])
            if extra and len(df) else None,
        }
        # Drop the helper columns so they don't appear in Excel
        data[view] = df.drop(columns=[c for c in df.columns if c.startswith("_bq_")])
        print(f"Pulled {view}: {len(df):,} rows")
    return data, controls


# ---------------------------------------------------------------------------
# 2. Validation checks
# ---------------------------------------------------------------------------
def run_checks(data, stats):
    """Return a list of check results: {check, result, detail}."""
    checks = []

    def add(check, passed, detail):
        checks.append({"check": check,
                       "result": "PASS" if passed else "FAIL",
                       "detail": detail})

    # Row counts above zero
    add(f"Row count > 0: {BASE_VIEW}", stats["view_rows"] > 0,
        f"{stats['view_rows']:,} rows")
    for view, df in data.items():
        add(f"Row count > 0: {view}", len(df) > 0, f"{len(df):,} rows")

    # No nulls in key columns
    add(f"No nulls in dc_name: {BASE_VIEW}", stats["null_dc_name"] == 0,
        f"{stats['null_dc_name']} null values")
    add(f"No nulls in order_month: {BASE_VIEW}", stats["null_order_month"] == 0,
        f"{stats['null_order_month']} null values")
    for view, columns in KEY_COLUMNS.items():
        for col in columns:
            nulls = int(data[view][col].isna().sum())
            add(f"No nulls in {col}: {view}", nulls == 0, f"{nulls} null values")

    # Freshness: latest order date is within the last 2 days
    latest = stats["latest_order"]
    now = datetime.now(timezone.utc)
    add("Latest order within 2 days",
        latest is not None and now - latest <= MAX_DATA_AGE,
        f"Latest order: {latest:%Y-%m-%d %H:%M} UTC" if latest else "No orders")

    return checks


# ---------------------------------------------------------------------------
# 3. Reconciliation
# ---------------------------------------------------------------------------
def reconcile_raw_vs_view(stats):
    """(a) Raw rows minus base view rows should equal the future-dated rows."""
    difference = stats["raw_rows"] - stats["view_rows"]
    passed = difference == stats["future_rows"]
    detail = (f"Raw {stats['raw_rows']:,} - view {stats['view_rows']:,} "
              f"= {difference:,}; future-dated rows = {stats['future_rows']:,}")
    return [{"check": "Raw order_items vs base view",
             "result": "PASS" if passed else "FAIL", "detail": detail}]


def reconcile_excel(path, controls):
    """(b) Read the Excel file back and compare it with BigQuery's totals."""
    results = []
    for view in VIEWS:
        df = pd.read_excel(path, sheet_name=view)
        bq_rows = controls[view]["rows"]
        results.append({
            "check": f"Excel rows match BigQuery: {view}",
            "result": "PASS" if len(df) == bq_rows else "FAIL",
            "detail": f"Excel {len(df):,} vs BigQuery {bq_rows:,}",
        })

        if controls[view]["net_revenue"] is not None:
            excel_total = df["net_revenue"].sum()
            bq_total = controls[view]["net_revenue"]
            # Compare to the cent. Adding decimals in a different order can
            # differ in the 10th decimal place, which is not a real difference.
            match = round(excel_total, 2) == round(bq_total, 2)
            results.append({
                "check": f"Excel net revenue matches BigQuery: {view}",
                "result": "PASS" if match else "FAIL",
                "detail": f"Excel {excel_total:,.2f} vs BigQuery {bq_total:,.2f}",
            })
    return results


# ---------------------------------------------------------------------------
# 4. Excel output
# ---------------------------------------------------------------------------
def summary_rows(run_stamp, stats, data, checks):
    """Rows for the Summary sheet (reconciliation rows are added later)."""
    rows = [
        {"section": "Run", "item": "Run timestamp (ET)",
         "value": run_stamp, "detail": ""},
        {"section": "Run", "item": "Data source",
         "value": "Simulated data (Google thelook_ecommerce public dataset)",
         "detail": "Not real company data"},
        {"section": "Row counts", "item": BASE_VIEW, "value": stats["view_rows"],
         "detail": "Base view; not exported to Excel"},
    ]
    for view, df in data.items():
        rows.append({"section": "Row counts", "item": view,
                     "value": len(df), "detail": ""})
    for c in checks:
        rows.append({"section": "Validation", "item": c["check"],
                     "value": c["result"], "detail": c["detail"]})
    return rows


def format_sheet(ws, table_name):
    """Turn the sheet into a named Excel table and apply formatting."""
    last_col = get_column_letter(ws.max_column)
    table = Table(displayName=table_name, ref=f"A1:{last_col}{ws.max_row}")
    # The table style adds banded rows and filter buttons on the header row
    table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2",
                                          showRowStripes=True)
    ws.add_table(table)

    ws.freeze_panes = "A2"  # keep header row visible when scrolling

    for col_idx, header_cell in enumerate(ws[1], start=1):
        header_cell.font = Font(bold=True)
        name = header_cell.value

        # Pick a number format based on the column name
        if name in MONEY_COLS:
            fmt = "#,##0.00"
        elif name in PERCENT_COLS:
            fmt = "0.0%"
        elif name in DECIMAL_COLS:
            fmt = "#,##0.0"
        elif name in COUNT_COLS:
            fmt = "#,##0"
        elif name in DATE_COLS:
            fmt = "yyyy-mm-dd"
        else:
            fmt = None

        if fmt:
            for (cell,) in ws.iter_rows(min_row=2, min_col=col_idx,
                                        max_col=col_idx):
                cell.number_format = fmt

        # Simple column width: header length or 12, whichever is larger
        ws.column_dimensions[get_column_letter(col_idx)].width = \
            max(len(str(name)) + 4, 12)


def write_report(path, summary, data):
    # parents=False: if OneDrive itself is missing, fail instead of
    # quietly creating a folder that never syncs
    OUTPUT_DIR.mkdir(exist_ok=True)

    # Step A: write raw data with pandas
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        pd.DataFrame(summary).to_excel(writer, sheet_name="Summary", index=False)
        for view, df in data.items():
            df.to_excel(writer, sheet_name=view, index=False)

    # Step B: reopen with openpyxl and apply table + formatting
    wb = load_workbook(path)
    format_sheet(wb["Summary"], "Summary")
    wb["Summary"].column_dimensions["B"].width = 50
    wb["Summary"].column_dimensions["C"].width = 30
    wb["Summary"].column_dimensions["D"].width = 60
    for view, table_name in VIEWS.items():
        format_sheet(wb[view], table_name)
    wb.save(path)
    print(f"Saved {path}")


def add_reconciliation_to_summary(path, recon):
    """Append reconciliation results to the Summary table."""
    wb = load_workbook(path)
    ws = wb["Summary"]
    for r in recon:
        ws.append(["Reconciliation", r["check"], r["result"], r["detail"]])
    # Stretch the named table so it includes the new rows
    ws.tables["Summary"].ref = f"A1:D{ws.max_row}"
    wb.save(path)


def write_status(status_row):
    """Append the run to logs/run_log.csv and overwrite refresh_status.xlsx."""
    # Run log: one line per run, kept forever (history)
    RUN_LOG.parent.mkdir(exist_ok=True)
    is_new = not RUN_LOG.exists()
    with open(RUN_LOG, "a", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=STATUS_COLUMNS)
        if is_new:
            writer.writeheader()
        writer.writerow(status_row)

    # Status file: only the latest run, as a named table for Power Automate
    OUTPUT_DIR.mkdir(exist_ok=True)
    pd.DataFrame([status_row], columns=STATUS_COLUMNS).to_excel(
        STATUS_FILE, sheet_name="RefreshStatus", index=False)
    wb = load_workbook(STATUS_FILE)
    ws = wb["RefreshStatus"]
    last_col = get_column_letter(ws.max_column)
    table = Table(displayName="RefreshStatus", ref=f"A1:{last_col}2")
    table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2")
    ws.add_table(table)
    for cell in ws[1]:
        cell.font = Font(bold=True)
        ws.column_dimensions[cell.column_letter].width = max(len(cell.value) + 4, 12)
    wb.save(STATUS_FILE)
    print(f"Saved {STATUS_FILE}")


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------
def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--simulate-failure", action="store_true",
                        help="Force a failed run to demo the failure alert")
    args = parser.parse_args()

    # One Eastern-time stamp, reused everywhere a run time is written
    run_stamp = f"{datetime.now(EASTERN):%Y-%m-%d %H:%M:%S} ET"

    # Start with a FAILED status; it only becomes SUCCESS if everything works.
    status = {col: "" for col in STATUS_COLUMNS}
    status.update({"run_timestamp": run_stamp,
                   "status": "FAILED"})

    try:
        if args.simulate_failure:
            raise RuntimeError("Simulated failure (--simulate-failure flag)")

        client = bigquery.Client(project=PROJECT_ID)

        # Pull
        stats = get_base_view_stats(client)
        data, controls = pull_views(client)
        status["rows_order_items_enriched"] = stats["view_rows"]
        for view, df in data.items():
            status[f"rows_{view.removeprefix('vw_')}"] = len(df)

        # Validate
        checks = run_checks(data, stats)
        for c in checks:
            print(f"  [{c['result']}] {c['check']} ({c['detail']})")
        failed = [c for c in checks if c["result"] == "FAIL"]
        status["checks_passed"] = len(checks) - len(failed)
        status["checks_failed"] = len(failed)
        if failed:
            # Stop before writing, so the dashboard keeps the last good report
            raise ValueError(f"{len(failed)} validation check(s) failed: "
                             + "; ".join(c["check"] for c in failed))

        # Write Excel, then reconcile (a) raw vs view and (b) Excel vs BigQuery
        write_report(REPORT_FILE, summary_rows(run_stamp, stats, data, checks), data)
        recon = reconcile_raw_vs_view(stats) + reconcile_excel(REPORT_FILE, controls)
        add_reconciliation_to_summary(REPORT_FILE, recon)
        for r in recon:
            print(f"  [{r['result']}] {r['check']} ({r['detail']})")

        recon_failed = [r for r in recon if r["result"] == "FAIL"]
        status["reconciliation_result"] = (
            f"PASS ({len(recon)}/{len(recon)})" if not recon_failed
            else f"FAIL ({len(recon_failed)}/{len(recon)} failed)")
        if recon_failed:
            raise ValueError("Reconciliation failed: "
                             + "; ".join(r["check"] for r in recon_failed))

        status["status"] = "SUCCESS"

    except Exception as e:
        status["error_message"] = f"{type(e).__name__}: {e}"
        print(f"RUN FAILED: {status['error_message']}")

    finally:
        # Always record the run, whether it worked or not
        write_status(status)

    print(f"Run status: {status['status']}")
    # Exit code 1 tells the scheduler that the run failed
    sys.exit(0 if status["status"] == "SUCCESS" else 1)


if __name__ == "__main__":
    main()
