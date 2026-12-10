# Car Dealer Sales Analytics

Python programs that analyse a car dealership's sales (`car_dealer_sales.xlsx`), published as a website
with a landing page that links to every report.

| Stage | Program | Report |
|---|---|---|
| Descriptive | `descriptive analysis/sales_analysis_report.py` | statistics and charts |
| Descriptive | `descriptive analysis/sales_interactive_dashboard.py` | filterable dashboard |
| Descriptive | `descriptive analysis/sales_chart.py` | Plotly sales chart |
| Descriptive | `descriptive analysis/sales_chart_make_and_type_wise.py` | make / type tables + chart |
| Diagnostic | `sales_diagnostic_report.py` | drill-down, tests, regression |
| Diagnostic | `sales_db_report.py` | Why? analysis from ClickHouse + Gemini AI chatbot |
| Predictive | `sales_predictive_report.py` | forecasts and simulations |
| Prescriptive | `sales_prescriptive_report.py` | optimisers and targets |

Not on the website: `load_sales_to_db.py` (loads the Excel file into ClickHouse; run automatically by
`sales_db_report.py` when needed),
`sales_why_report.py` (Claude version, local use only) and `hello.py`.

## How the website is built (Vercel)

- `build_site.py` runs each program and writes the reports plus the landing page to `public/`.
- `api/ask.py` and `api/health.py` are the chatbot functions for the Why? analysis.
- `vercel.json` tells Vercel to install `requirements-build.txt` and run `build_site.py`.
- `requirements.txt` lists what the chatbot functions need.

### Vercel environment variables

`CLICKHOUSE_HOST` (host name only), `CLICKHOUSE_PORT` = 8443, `CLICKHOUSE_USER`, `CLICKHOUSE_PASSWORD`,
`CLICKHOUSE_SECURE` = 1, `GEMINI_API_KEY`. Optional: `CLICKHOUSE_DATABASE`, `GEMINI_MODEL`.
ClickHouse Cloud's IP Access List must allow access from anywhere. If ClickHouse cannot be reached,
the other reports are still published and the landing page says the Why? analysis is missing.

### Updating

- Changed a program or the Excel file: upload the new file to GitHub; Vercel redeploys automatically.
- New sales in ClickHouse (`python3 load_sales_to_db.py`): redeploy in Vercel so the reports pick them up.
- New sales in the Excel file: upload it to GitHub. During the build, `sales_db_report.py` sees that this
  version of the file is not in ClickHouse and runs `load_sales_to_db.py` first. This needs a ClickHouse user
  that may write; with a read-only user the report uses what is already in the database.

## Run on your Mac

```bash
pip install -r requirements-build.txt google-genai
python3 build_site.py            # builds the whole site into public/  (open public/index.html)
python3 sales_db_report.py --serve   # the Why? report with the chatbot, locally
```
