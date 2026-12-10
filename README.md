# Distribution Operations, Inventory and Margin Reporting

An automated daily reporting pipeline for a multi-site distribution network. It moves data from BigQuery through Python and Excel/OneDrive to Power BI and Power Automate.

> **Data note:** All data is **simulated**. It comes from Google's public
> [`thelook_ecommerce`](https://console.cloud.google.com/marketplace/product/bigquery-public-data/thelook-ecommerce)
> sample dataset. It is not real company data.

![Power BI executive overview](screenshots/powerbi_executive_overview.png)

*Power BI executive overview. Full dashboard: [PDF export](screenshots/distribution_operations_dashboard.pdf).*

---

## Business Problem

A distribution business with several distribution centers (DCs) needs a single, trusted daily view of:

- **Operations:** order volume and revenue per DC, plus how fast items ship and get delivered
- **Quality:** return and cancellation rates per DC
- **Inventory:** how much stock is on hand, its value at cost, and how long it has been sitting
- **Margin:** which products and DCs earn the most margin, and where margin is thin

Without automation, this report has to be rebuilt by hand. That is slow and error-prone, and nobody can easily prove the numbers are right. This project refreshes the report every morning, validates and reconciles the data, and flags any failed refresh so it can be fixed quickly.

## Architecture

```
┌──────────────────┐   ┌──────────────────────┐   ┌────────────────────────┐   ┌──────────────────────┐
│ BigQuery         │   │ Python (report.py)   │   │ Excel files in         │   │ Power BI dashboard   │
│ public dataset + │──▶│ pull · validate ·    │──▶│ OneDrive               │──▶│                      │
│ 4 SQL views      │   │ reconcile · log      │   │ distribution_report    │   ├──────────────────────┤
└──────────────────┘   └──────────────────────┘   │ refresh_status         │──▶│ Power Automate alert │
                         ▲ launchd, 7:00 AM daily └────────────────────────┘   │ success/fail (Gmail) │
                                                                               └──────────────────────┘
```

1. **BigQuery:** four SQL views (saved in [`sql/`](sql/)) turn raw order, product, inventory and DC tables into reporting-ready tables.
2. **Python:** [`report.py`](report.py) pulls the views, runs data quality checks and reconciliations, and writes formatted Excel files.
3. **Excel / OneDrive:** the outputs are saved to a synced OneDrive folder. Every sheet is a **named Excel table**, so downstream tools can find the data reliably.
4. **Power BI:** connects to `distribution_report.xlsx` in OneDrive for the dashboard.
5. **Power Automate:** reads the `RefreshStatus` table in `refresh_status.xlsx` at 7:30 AM and sends a success or failure email (see [Monitoring and Alerts](#monitoring-and-alerts)).
6. **launchd:** the built-in macOS scheduler runs the pipeline every day at 7:00 AM.

## Repository Contents

| Path | Purpose |
|---|---|
| `report.py` | Main pipeline: pull, validate, write Excel, reconcile, log status |
| `sql/*.sql` | Definitions of the 4 BigQuery views (exported with `export_view_sql.py`) |
| `export_view_sql.py` | Pulls view definitions from `INFORMATION_SCHEMA.VIEWS` into `sql/` |
| `test_connection.py` | Quick check that Python can query BigQuery |
| `launchd/com.distribution-bi.report.plist` | Daily 7:00 AM schedule |
| `requirements.txt` | Python package versions |
| `screenshots/` | Dashboard and alert screenshots |

## BigQuery Views

| View | Grain (one row per…) | Exported to Excel |
|---|---|---|
| `vw_order_items_enriched` | order item, joined to product and DC | No (base view; row count only) |
| `vw_dc_monthly_kpis` | DC per month | Yes → table `DCMonthlyKPIs` |
| `vw_inventory_aging` | DC, category and age bucket | Yes → table `InventoryAging` |
| `vw_product_margin` | DC and product | Yes → table `ProductMargin` |

## KPI Definitions

| KPI | Definition |
|---|---|
| **Orders** | Count of distinct order IDs |
| **Items** | Count of order items (units ordered) |
| **Net revenue** | Sum of sale price, **excluding cancelled and returned items** |
| **Net gross margin** | Sum of (sale price − product cost), excluding cancelled and returned items |
| **Margin %** | Net gross margin ÷ net revenue |
| **Avg hours to ship** | Average hours from order created to shipped |
| **Avg hours to deliver** | Average hours from order created to delivered |
| **Return rate** | Returned items ÷ all items |
| **Cancel rate** | Cancelled items ÷ all items |
| **MoM growth** | (Net revenue this month − last month) ÷ last month, per DC |
| **Revenue rank in month** | DC's rank by net revenue within the month (1 = highest) |
| **Units on hand** | Inventory units received but not yet sold |
| **Inventory value at cost** | Sum of cost for units on hand |
| **Age bucket** | Days since the unit was received: 0–30, 31–90, 91–180, 180+ |
| **Margin rank in DC** | Product's rank by gross margin within its DC |
| **Share of DC margin** | Product gross margin ÷ total gross margin of its DC |

## Data Quality and Reconciliation Checks

Each run records its results on the **Summary** sheet of `distribution_report.xlsx`.

**Validation checks** run *before* the Excel file is written. If any check fails, the run stops, and the previous good report stays in place.

- Row count is above zero for every view, including the base view
- No nulls in key columns: `dc_name` in every view, and `order_month` where it exists
- **Freshness:** the latest order is within the last 2 days

**Reconciliation** runs after the Excel file is written:

- **(a) Raw vs base view:** raw `order_items` rows − base view rows must equal the number of **future-dated rows** the view filters out. The simulated dataset contains orders dated in the future. All three counts come from **one query**, so they describe the same moment.
- **(b) Excel vs BigQuery:** the Excel file is read back. Every sheet's row count and the **total net revenue** must match the control totals that BigQuery calculated in the same query as the data. Revenue is compared to the cent.

## Logging and Alerting

- Every run appends a line to `logs/run_log.csv`, a full history kept on the local machine.
- Every run overwrites `refresh_status.xlsx` with one named table, **`RefreshStatus`**:

  | Column | Meaning |
  |---|---|
  | `run_timestamp` | Run start time in US Eastern time, e.g. `2026-12-09 20:50:15 ET` |
  | `status` | `SUCCESS` or `FAILED` |
  | `rows_*` | Row count per view |
  | `checks_passed` / `checks_failed` | Validation check results |
  | `reconciliation_result` | e.g. `PASS (5/5)` |
  | `error_message` | Error text when the run fails |

- A run is marked `SUCCESS` only if every step completes. Any error makes it `FAILED`, and the script exits with code 1.
- `--simulate-failure` forces a failed run, to demo the alert.

## How to Run

**Prerequisites:** Python 3.10+ and the [Google Cloud CLI](https://cloud.google.com/sdk/docs/install).

Set up the environment and log in:

```bash
python3 -m venv .venv
.venv/bin/pip install -r requirements.txt
gcloud auth application-default login
gcloud auth application-default set-quota-project <your-gcp-project>
```

Update `PROJECT_ID` and `OUTPUT_DIR` at the top of `report.py` for your setup. Then:

```bash
.venv/bin/python test_connection.py              # check the BigQuery connection
.venv/bin/python report.py                       # normal run
.venv/bin/python report.py --simulate-failure    # demo a failed run
.venv/bin/python export_view_sql.py              # refresh sql/ from BigQuery
```

**Schedule daily at 7:00 AM (macOS).** First edit the paths in the plist. Then:

```bash
cp launchd/com.distribution-bi.report.plist ~/Library/LaunchAgents/
launchctl bootstrap gui/$(id -u) ~/Library/LaunchAgents/com.distribution-bi.report.plist
launchctl kickstart gui/$(id -u)/com.distribution-bi.report    # optional: run now to test
```

To remove the schedule:

```bash
launchctl bootout gui/$(id -u)/com.distribution-bi.report
```

If the Mac is asleep at 7:00, the job runs when it wakes. If the Mac is shut down, that day's run is skipped.

## Power BI Dashboard

The dashboard connects to `distribution_report.xlsx` in OneDrive. It shows KPI cards (net revenue, gross margin %, return rate, items shipped, sell-through %), net revenue by month, and net revenue and gross margin % by distribution center. The screenshot is at the top of this page.

- [Full dashboard (PDF export)](screenshots/distribution_operations_dashboard.pdf)

## Monitoring and Alerts

A scheduled **Power Automate** flow runs every day at **7:30 AM**, 30 minutes after the 7:00 AM refresh:

1. It reads the `RefreshStatus` table from `refresh_status.xlsx` in OneDrive (Excel Online connector).
2. It checks the `status` column.
3. It sends a **Gmail** alert: a success email or a failure email. Each email includes the **run time**, **checks passed** and **reconciliation result**. The failure email also includes the error message.

To test the failure path, run `report.py --simulate-failure` before the flow runs.

> **Note:** Don't keep the output files open in Excel Online. An open browser session can save its own copy and overwrite the file synced from the Mac.

## Tech Stack

BigQuery (SQL) · Python (pandas, google-cloud-bigquery, openpyxl) · Excel · OneDrive · Power BI · Power Automate · macOS launchd
