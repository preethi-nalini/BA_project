"""
Load the car dealer sales from Excel into a ClickHouse database.

What it creates (in the database "car_sales" by default):
    sales         one row per sale. Engine ReplacingMergeTree: if a Sale ID is loaded again,
                  the newest version replaces the old one, so re-running never duplicates sales.
    load_log      one row each time this script runs (file, its SHA-256 fingerprint, rows read / added /
                  updated / rejected). sales_db_report.py uses the fingerprint to see whether the current
                  Excel file is already in the database, and runs this script for you if it is not.
    sales_detail  a VIEW with the latest version of every sale plus margin % and discount %.
                  Use this for analysis:  SELECT * FROM car_sales.sales_detail

How to run (Terminal, in this folder):
    pip install pandas openpyxl clickhouse-connect
    python3 load_sales_to_db.py                          # car_dealer_sales.xlsx -> ClickHouse
    python3 load_sales_to_db.py --excel other_file.xlsx   # load another workbook (same columns)
    python3 load_sales_to_db.py --replace                 # empty the sales table and load from scratch

Where is ClickHouse? By default a server on this Mac (localhost, HTTP port 8123, user "default",
no password). For another server or ClickHouse Cloud, set these first (or use the matching --options):
    export CLICKHOUSE_HOST="abc123.eu-west-1.aws.clickhouse.cloud"
    export CLICKHOUSE_PORT=8443
    export CLICKHOUSE_USER="default"
    export CLICKHOUSE_PASSWORD="your-password"
    export CLICKHOUSE_SECURE=1

Then run the analysis on the database:
    python3 sales_db_report.py
"""
import argparse
import hashlib
import os
import sys
from datetime import datetime
from decimal import Decimal
from pathlib import Path

import pandas as pd

try:
    import clickhouse_connect
except ImportError:
    sys.exit("The ClickHouse client is not installed. Run:  pip install clickhouse-connect")

folder = Path(__file__).resolve().parent
env = os.environ.get

def clean_host(host, port, secure):
    """Accept a host pasted as a URL (https://name:8443/...) and turn on HTTPS for ClickHouse Cloud."""
    h = host.strip()
    if "://" in h:
        scheme, h = h.split("://", 1)
        secure = secure or scheme.lower() == "https"
    h = h.split("/")[0]
    if ":" in h:
        h, p = h.rsplit(":", 1)
        if p.isdigit() and not port:
            port = int(p)
    secure = secure or h.endswith(".clickhouse.cloud") or port == 8443
    return h, port, secure


cli = argparse.ArgumentParser(description="Load car sales from Excel into ClickHouse.")
cli.add_argument("--excel", help="Excel file (default: car_dealer_sales.xlsx next to this script or in ~/Downloads)")
cli.add_argument("--sheet", default="Sales", help="sheet name (default: Sales)")
cli.add_argument("--database", default=env("CLICKHOUSE_DATABASE", "car_sales"), help="ClickHouse database (default: car_sales)")
cli.add_argument("--host", default=env("CLICKHOUSE_HOST", "localhost"))
cli.add_argument("--port", type=int, default=int(env("CLICKHOUSE_PORT", "0")) or None, help="HTTP(S) port (default 8123, or 8443 with --secure)")
cli.add_argument("--user", default=env("CLICKHOUSE_USER", "default"))
cli.add_argument("--secure", action="store_true", default=env("CLICKHOUSE_SECURE", "") in ("1", "true", "yes"), help="use HTTPS (ClickHouse Cloud)")
cli.add_argument("--replace", action="store_true", help="delete all sales in the database before loading")
args = cli.parse_args()
args.host, args.port, args.secure = clean_host(args.host, args.port, args.secure)

# Excel column -> database column
COLUMNS = {
    "Sale ID": "sale_id", "Date": "sale_date", "Salesperson": "salesperson", "Make": "make", "Model": "model",
    "Type": "vehicle_type", "Payment": "payment", "Dealer Cost ($)": "dealer_cost", "List Price ($)": "list_price",
    "Discount ($)": "discount", "Sale Price ($)": "sale_price", "Gross Profit ($)": "gross_profit",
}
MONEY = ["dealer_cost", "list_price", "discount", "sale_price", "gross_profit"]
TEXT = ["sale_id", "salesperson", "make", "model", "vehicle_type", "payment"]


def schema(db):
    return [
        f"CREATE DATABASE IF NOT EXISTS {db}",
        f"""CREATE TABLE IF NOT EXISTS {db}.sales (
            sale_id      String,
            sale_date    Date,
            salesperson  LowCardinality(String),
            make         LowCardinality(String),
            model        LowCardinality(String),
            vehicle_type LowCardinality(String),           -- New / Used
            payment      LowCardinality(String),           -- Cash / Finance / Lease
            dealer_cost  Decimal(12, 2),
            list_price   Decimal(12, 2),
            discount     Decimal(12, 2),
            sale_price   Decimal(12, 2),
            gross_profit Decimal(12, 2),
            source_file  String,
            loaded_at    DateTime64(3),
            CONSTRAINT list_price_positive CHECK list_price > 0,
            CONSTRAINT sale_price_positive CHECK sale_price > 0,
            CONSTRAINT discount_not_negative CHECK discount >= 0
        )
        ENGINE = ReplacingMergeTree(loaded_at)
        ORDER BY sale_id""",
        f"""CREATE TABLE IF NOT EXISTS {db}.load_log (
            loaded_at     DateTime64(3),
            source_file   String,
            rows_read     UInt32,
            rows_inserted UInt32,
            rows_updated  UInt32,
            rows_rejected UInt32,
            replaced      UInt8,
            file_sha256   String
        )
        ENGINE = MergeTree
        ORDER BY loaded_at""",
        f"ALTER TABLE {db}.load_log ADD COLUMN IF NOT EXISTS file_sha256 String",   # databases made before this column
        f"""CREATE OR REPLACE VIEW {db}.sales_detail AS
        SELECT sale_id, sale_date, salesperson, make, model, vehicle_type, payment,
               dealer_cost, list_price, discount, sale_price, gross_profit,
               round(toFloat64(gross_profit) * 100 / toFloat64(sale_price), 2) AS margin_pct,
               round(toFloat64(discount) * 100 / toFloat64(list_price), 2)     AS discount_pct
        FROM {db}.sales FINAL""",
    ]


# ----------------------------------------------------------------------------
# 1. READ AND CHECK THE EXCEL FILE
# ----------------------------------------------------------------------------
if args.excel:
    excel_file = Path(args.excel).expanduser()
else:
    candidates = [folder / "car_dealer_sales.xlsx", Path.home() / "Downloads" / "car_dealer_sales.xlsx"]
    excel_file = next((p for p in candidates if p.exists()), candidates[0])
if not excel_file.exists():
    sys.exit(f"Could not find {excel_file}. Put car_dealer_sales.xlsx next to this script or use --excel.")
if not args.database.replace("_", "").isalnum():
    sys.exit("The database name may only contain letters, digits and _")

print(f"Reading {excel_file} (sheet '{args.sheet}')")
file_sha256 = hashlib.sha256(excel_file.read_bytes()).hexdigest()   # fingerprint of exactly this version of the file
raw = pd.read_excel(excel_file, sheet_name=args.sheet)
missing = [c for c in COLUMNS if c not in raw.columns]
if missing:
    sys.exit(f"The sheet is missing these columns: {', '.join(missing)}")

# Keep only real sales rows: drops the TOTAL row, blank rows and the note at the bottom
raw = raw[raw["Sale ID"].astype(str).str.match(r"^S\d+")].rename(columns=COLUMNS)[list(COLUMNS.values())]
rows_read = len(raw)

for c in TEXT:
    raw[c] = raw[c].astype("string").str.strip()
raw["sale_date"] = pd.to_datetime(raw["sale_date"], errors="coerce")
for c in MONEY:
    raw[c] = pd.to_numeric(raw[c], errors="coerce")

problems = []                                   # (sale id, reason) for rows that are not loaded
warnings = []                                   # loaded, but worth a look
ok = pd.Series(True, index=raw.index)
for c in ["sale_date"] + TEXT + MONEY:
    bad = raw[c].isna() | (raw[c].astype(str).str.len() == 0)
    for sid in raw.loc[bad & ok, "sale_id"]:
        problems.append((sid, f"{c} is empty or not valid"))
    ok &= ~bad
for test, why in [(raw["list_price"] <= 0, "list price must be above 0"),
                  (raw["sale_price"] <= 0, "sale price must be above 0"),
                  (raw["discount"] < 0, "discount cannot be negative"),
                  (raw["dealer_cost"] < 0, "dealer cost cannot be negative")]:
    for sid in raw.loc[test & ok, "sale_id"]:
        problems.append((sid, why))
    ok &= ~test
dupes = raw["sale_id"].duplicated(keep="last") & ok
for sid in raw.loc[dupes, "sale_id"]:
    problems.append((sid, "Sale ID appears more than once in the file; the last one is kept"))
ok &= ~dupes

good = raw[ok].copy()
# Arithmetic checks: sale = list - discount, profit = sale - cost (warn only; the file's own values are kept)
for r in good.itertuples():
    if abs(r.list_price - r.discount - r.sale_price) > 1:
        warnings.append((r.sale_id, f"list - discount = {r.list_price - r.discount:,.0f} but sale price is {r.sale_price:,.0f}"))
    if abs(r.sale_price - r.dealer_cost - r.gross_profit) > 1:
        warnings.append((r.sale_id, f"sale - cost = {r.sale_price - r.dealer_cost:,.0f} but gross profit is {r.gross_profit:,.0f}"))

# ----------------------------------------------------------------------------
# 2. WRITE TO CLICKHOUSE
# ----------------------------------------------------------------------------
try:
    client = clickhouse_connect.get_client(host=args.host, port=args.port, username=args.user,
                                           password=env("CLICKHOUSE_PASSWORD", ""), secure=args.secure)
except Exception as e:
    sys.exit(f"Could not connect to ClickHouse at {args.host}: {e}\n"
             "Is the server running? (On this Mac:  clickhouse server  in another Terminal window.)")

db = args.database
for stmt in schema(db):
    client.command(stmt)

now = datetime.now()
if args.replace:
    client.command(f"TRUNCATE TABLE {db}.sales")
existing = {r[0] for r in client.query(f"SELECT DISTINCT sale_id FROM {db}.sales").result_rows}   # empty on the first load
cents = lambda v: Decimal(str(round(float(v), 2)))
rows = [[r.sale_id, r.sale_date.date(), r.salesperson, r.make, r.model, r.vehicle_type, r.payment,
         cents(r.dealer_cost), cents(r.list_price), cents(r.discount), cents(r.sale_price), cents(r.gross_profit),
         excel_file.name, now] for r in good.itertuples()]
if rows:
    client.insert(f"{db}.sales", rows, column_names=["sale_id", "sale_date", "salesperson", "make", "model",
                                                     "vehicle_type", "payment", "dealer_cost", "list_price", "discount",
                                                     "sale_price", "gross_profit", "source_file", "loaded_at"])
inserted = sum(1 for r in rows if r[0] not in existing)
updated = len(rows) - inserted
client.insert(f"{db}.load_log", [[now, str(excel_file), rows_read, inserted, updated, len(problems), int(args.replace),
                                  file_sha256]],
              column_names=["loaded_at", "source_file", "rows_read", "rows_inserted", "rows_updated", "rows_rejected",
                            "replaced", "file_sha256"])
# Merge replaced versions now (ClickHouse would also do it later by itself; the view uses FINAL either way)
client.command(f"OPTIMIZE TABLE {db}.sales FINAL")

# ----------------------------------------------------------------------------
# 3. SUMMARY
# ----------------------------------------------------------------------------
total, first, last, n_people, n_vehicles = client.query(
    f"SELECT count(), min(sale_date), max(sale_date), uniqExact(salesperson), uniqExact(make, model) "
    f"FROM {db}.sales_detail").result_rows[0]
client.close()

print(f"ClickHouse: {args.host}, database {db}")
print(f"  rows read {rows_read}, added {inserted}, updated {updated}, rejected {len(problems)}")
print(f"  database now holds {total} sales ({first} to {last}), {n_people} salespeople, {n_vehicles} vehicles")
for sid, why in problems:
    print(f"  NOT LOADED {sid}: {why}")
for sid, why in warnings:
    print(f"  check {sid}: {why}")
print("\nNext: python3 sales_db_report.py")
