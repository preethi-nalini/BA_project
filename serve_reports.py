"""
Build every car dealer sales report and serve them from one local web page.

How to run (Terminal):
    pip install -r requirements.txt
    python3 serve_reports.py              # http://localhost:8000 (or set PORT / pass --port)

Each report script is run once at startup with car_dealer_sales.xlsx; its HTML output is
copied into ./site/ and listed on the index page. Restart the server to rebuild after
changing the data or a script.
"""

import argparse
import html
import os
import shutil
import subprocess
import sys
import time
from functools import partial
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

ROOT = Path(__file__).resolve().parent
SITE = ROOT / "site"

REPORTS = [
    ("Interactive dashboard", "Descriptive statistics with dynamic, filterable charts.",
     "sales_interactive_dashboard.py", "sales_interactive_dashboard.html", []),
    ("Analysis report", "Descriptive statistics and every common chart type in one page.",
     "sales_analysis_report.py", "sales_analysis_report.html", []),
    ("Diagnostic report", "Why did it happen? Drill-downs, statistical tests and regression.",
     "sales_diagnostic_report.py", "sales_diagnostic_report.html", []),
    ("\u201cWhy?\u201d report", "Diagnostic report plus a why-panel for any make, model or salesperson.",
     "sales_why_report.py", "sales_why_report.html", ["--no-open"]),
    ("Predictive report", "What is likely to happen next? Forecasts for the coming months.",
     "sales_predictive_report.py", "sales_predictive_report.html", []),
    ("Prescriptive report", "What should we do? Optimised stock and pricing recommendations.",
     "sales_prescriptive_report.py", "sales_prescriptive_report.html", []),
    ("Monthly sales chart", "Plotly chart of sales over time.",
     "sales_chart.py", "sales_chart.html", []),
    ("Sales by make and type", "Plotly chart broken down by make and vehicle type.",
     "sales_chart_make_and_type_wise.py", "sales_chart.html", []),
]


def build():
    SITE.mkdir(exist_ok=True)
    env = {**os.environ, "BROWSER": "true", "MPLBACKEND": "Agg"}
    built = []
    for title, blurb, script, output, extra in REPORTS:
        target = Path(script).stem + ".html"
        started = time.time()
        result = subprocess.run([sys.executable, script, *extra], cwd=ROOT, env=env,
                                capture_output=True, text=True, timeout=600)
        produced = ROOT / output
        if result.returncode == 0 and produced.exists():
            shutil.move(produced, SITE / target)
            print(f"  built {target}  ({time.time() - started:.1f}s)", flush=True)
            built.append((title, blurb, target, None))
        else:
            error = (result.stderr or result.stdout).strip().splitlines()[-1:] or ["unknown error"]
            print(f"  FAILED {script}: {error[0]}", flush=True)
            built.append((title, blurb, None, error[0]))
    (SITE / "index.html").write_text(index_page(built), encoding="utf-8")


def index_page(built):
    items = []
    for title, blurb, target, error in built:
        if target:
            items.append(f'<li><a href="{target}"><strong>{html.escape(title)}</strong>'
                         f'<span>{html.escape(blurb)}</span></a></li>')
        else:
            items.append(f'<li class="failed"><div><strong>{html.escape(title)}</strong>'
                         f'<span>Could not be built: {html.escape(error)}</span></div></li>')
    return f"""<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Car dealer sales reports</title>
<style>
  :root {{ --bg: #f6f7f9; --card: #ffffff; --ink: #1c2330; --muted: #5b6676; --accent: #1f5fbf; }}
  * {{ box-sizing: border-box; }}
  body {{ margin: 0; background: var(--bg); color: var(--ink);
         font: 16px/1.5 system-ui, -apple-system, "Segoe UI", sans-serif; }}
  main {{ max-width: 760px; margin: 0 auto; padding: 48px 20px; display: flex; flex-direction: column; gap: 24px; }}
  h1 {{ margin: 0; font-size: 28px; line-height: 1.2; text-wrap: balance; }}
  p {{ margin: 0; color: var(--muted); }}
  ul {{ list-style: none; margin: 0; padding: 0; display: flex; flex-direction: column; gap: 10px; }}
  li > a, li > div {{ display: flex; flex-direction: column; gap: 2px; padding: 16px 18px; background: var(--card);
                     border: 1px solid #e2e5ea; border-radius: 10px; color: inherit; text-decoration: none; }}
  li > a:hover, li > a:focus-visible {{ border-color: var(--accent); outline: none; }}
  li > a strong {{ color: var(--accent); }}
  li span {{ color: var(--muted); font-size: 15px; }}
  li.failed span {{ color: #a3341f; }}
</style>
</head>
<body>
<main>
  <header style="display:flex;flex-direction:column;gap:8px">
    <h1>Car dealer sales reports</h1>
    <p>Generated from car_dealer_sales.xlsx. Pick a report to open it.</p>
  </header>
  <ul>{''.join(items)}</ul>
</main>
</body>
</html>
"""


def main():
    cli = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    cli.add_argument("--host", default="0.0.0.0")
    cli.add_argument("--port", type=int, default=int(os.environ.get("PORT", 8000)))
    cli.add_argument("--build-only", action="store_true",
                     help="Generate ./site/ and exit without serving (used by the Vercel build).")
    args = cli.parse_args()

    print("Building reports...", flush=True)
    build()
    if args.build_only:
        return
    handler = partial(SimpleHTTPRequestHandler, directory=str(SITE))
    httpd = ThreadingHTTPServer((args.host, args.port), handler)
    print(f"Serving reports on http://localhost:{args.port}/", flush=True)
    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        pass


if __name__ == "__main__":
    main()
