"""
Builds the website: runs every report program and makes a landing page that links to each report.

Vercel runs this on every deployment (see vercel.json). You can also run it on your Mac:
    pip install -r requirements-build.txt
    python3 build_site.py              # then open public/index.html

Each program runs in its own temporary folder next to a copy of car_dealer_sales.xlsx, exactly as it does
on your Mac, and its HTML report is copied into public/. Your program files are not changed.
If one program fails (for example the database report when ClickHouse is not reachable), the others are
still published and the landing page says which one is missing.

sales_why_report.py is deliberately NOT built or linked (it is the Claude version, kept for local use).
"""
import html
import os
import shutil
import subprocess
import sys
import tempfile
import time
from datetime import datetime, timezone
from pathlib import Path

ROOT = Path(__file__).resolve().parent
OUT = ROOT / "public"
EXCEL = ROOT / "car_dealer_sales.xlsx"

# (section, title, program, file the program writes, page name on the site, description, needs)
REPORTS = [
    ("Descriptive analysis", "What happened?", [
        ("Descriptive report", "descriptive analysis/sales_analysis_report.py", "sales_analysis_report.html",
         "descriptive_report.html", "Summary statistics and every common chart type: trends, distributions, "
         "makes, salespeople and payment methods.", None),
        ("Interactive dashboard", "descriptive analysis/sales_interactive_dashboard.py", "sales_interactive_dashboard.html",
         "interactive_dashboard.html", "Filter by make, type, salesperson, payment, date or price and every "
         "statistic and chart updates instantly.", None),
        ("Sales chart", "descriptive analysis/sales_chart.py", "sales_chart.html",
         "sales_chart.html", "Interactive Plotly chart of the sales over time.", None),
        ("Sales by make and type", "descriptive analysis/sales_chart_make_and_type_wise.py", "sales_chart.html",
         "sales_chart_make_type.html", "Make-wise and type-wise (new vs used) sales tables: units, revenue, "
         "profit and margin, with the interactive sales chart.", "console"),
    ]),
    ("Diagnostic analysis", "Why did it happen?", [
        ("Diagnostic report", "sales_diagnostic_report.py", "sales_diagnostic_report.html",
         "diagnostic_report.html", "Variance bridge, click-through drill-down, discount vs margin explorer, "
         "statistical tests and regression.", None),
        ("Why? analysis with AI chatbot", "sales_db_report.py", "sales_db_report.html",
         "why_analysis_ai.html", "Reads the sales from the ClickHouse database. Diagnoses why any make, model, "
         "salesperson or month sells more or less, with a Gemini AI analyst you can chat with.", "clickhouse"),
    ]),
    ("Predictive analysis", "What is likely to happen?", [
        ("Predictive report", "sales_predictive_report.py", "sales_predictive_report.html",
         "predictive_report.html", "Sales forecasts with ranges, Monte Carlo target simulator, salesperson "
         "projections and a deal profit calculator.", None),
    ]),
    ("Prescriptive analysis", "What should we do?", [
        ("Prescriptive report", "sales_prescriptive_report.py", "sales_prescriptive_report.html",
         "prescriptive_report.html", "Discount-policy optimiser, deal-approval threshold, stock-mix optimiser, "
         "policy comparison and target setting.", None),
    ]),
]
OTHER_PROGRAMS = [
    ("load_sales_to_db.py", "Loads car_dealer_sales.xlsx into the ClickHouse database used by the Why? analysis. "
                            "Run it on your Mac whenever the Excel file changes, then redeploy."),
    ("build_site.py", "Builds this website: runs every report program and writes this page."),
]


def run_program(program):
    """Runs one program in a temporary folder with the Excel file; returns (folder, error or None, printed text)."""
    src = ROOT / program
    work = Path(tempfile.mkdtemp(prefix="report_"))
    if not src.exists():
        return work, f"{program} is not in the repository (upload it to GitHub)", ""
    if not EXCEL.exists():
        return work, f"{EXCEL.name} is not in the repository (upload it to GitHub)", ""
    shutil.copy2(src, work / src.name)
    shutil.copy2(EXCEL, work / EXCEL.name)
    env = dict(os.environ, BROWSER="true", MPLBACKEND="Agg", PYTHONWARNINGS="ignore")   # never try to open a browser
    args = [sys.executable, src.name] + (["--no-open"] if src.name == "sales_db_report.py" else [])
    t0 = time.time()
    try:
        p = subprocess.run(args, cwd=work, env=env, capture_output=True, text=True, timeout=600)
    except subprocess.TimeoutExpired:
        return work, "took longer than 10 minutes", ""
    print(f"\n--- {program}  ({time.time() - t0:.0f}s, exit code {p.returncode})")
    print("\n".join((p.stdout + p.stderr).strip().splitlines()[-8:]))
    if p.returncode != 0:
        last = [l for l in (p.stderr or p.stdout).strip().splitlines() if l.strip()]
        return work, (last[-1] if last else f"exit code {p.returncode}"), p.stdout
    return work, None, p.stdout


def code_page(program):
    """An HTML page showing a program's source code."""
    path = ROOT / program
    code = path.read_text(encoding="utf-8") if path.exists() else f"# {program} is not in the repository."
    name = Path(program).name
    return f"""<!DOCTYPE html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>{html.escape(name)}</title><style>
body{{margin:0;font-family:-apple-system,Segoe UI,Roboto,sans-serif;background:#f5f7fb;color:#1e293b}}
header{{background:#1f3864;color:#fff;padding:14px 22px;display:flex;gap:16px;align-items:center}}
header a{{color:#bfdbfe;text-decoration:none}} h1{{font-size:18px;margin:0;font-family:ui-monospace,Menlo,monospace}}
pre{{margin:18px;padding:16px;background:#fff;border:1px solid #e2e8f0;border-radius:10px;overflow:auto;font-size:12.5px;line-height:1.5}}
</style></head><body><header><a href="../index.html">← All reports</a><h1>{html.escape(program)}</h1>
<span style="opacity:.75;font-size:13px">{len(code.splitlines())} lines</span></header>
<pre><code>{html.escape(code)}</code></pre></body></html>"""


def code_name(program):
    return program.replace(" ", "_").replace("/", "__").replace(".py", ".html")


def landing_page(results):
    built = sum(1 for r in results.values() if r is None)
    total = len(results)
    when = datetime.now(timezone.utc).strftime("%d %b %Y, %H:%M UTC")
    sections = []
    for section, question, items in REPORTS:
        cards = []
        for title, program, _, page, desc, needs in items:
            err = results[program]
            badge = ('<span class="tag db">ClickHouse + Gemini AI</span>' if needs == "clickhouse"
                     else '<span class="tag">Excel data</span>')
            if err is None:
                action = f'<a class="btn" href="{page}">Open report →</a>'
            elif "not in the repository" in err:
                action = '<span class="missing">Not available: the program file was not uploaded to GitHub.</span>'
            else:
                action = ('<span class="missing">Not available in this deployment'
                          + (": the database could not be reached" if needs == "clickhouse" else "")
                          + '. See the Vercel build log.</span>')
            cards.append(f"""<div class="card{' off' if err else ''}">
  <div class="top">{badge}</div>
  <h3>{html.escape(title)}</h3>
  <p>{html.escape(desc)}</p>
  <div class="prog">{html.escape(Path(program).name)}</div>
  <div class="acts">{action}<a class="code" href="code/{code_name(program)}">View code</a></div>
</div>""")
        sections.append(f"""<section><h2>{html.escape(section)} <span>{html.escape(question)}</span></h2>
<div class="grid">{''.join(cards)}</div></section>""")
    others = "".join(f"""<li><a href="code/{code_name(p)}"><code>{html.escape(p)}</code></a> {html.escape(d)}</li>"""
                     for p, d in OTHER_PROGRAMS)
    return f"""<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>Car Dealer Sales Analytics</title>
<style>
  :root {{ --brand:#1f3864; --accent:#2563eb; --line:#e2e8f0; --mute:#64748b; }}
  * {{ box-sizing:border-box; }}
  body {{ margin:0; font-family:-apple-system,BlinkMacSystemFont,"Segoe UI",Roboto,sans-serif; background:#f5f7fb; color:#1e293b; }}
  header {{ background:linear-gradient(135deg,#1f3864,#2c5aa0); color:#fff; padding:44px 24px 40px; }}
  .wrap {{ max-width:1120px; margin:0 auto; }}
  header h1 {{ margin:0 0 8px; font-size:32px; }}
  header p {{ margin:0; opacity:.88; font-size:16px; max-width:720px; line-height:1.5; }}
  .stages {{ display:flex; gap:8px; flex-wrap:wrap; margin-top:20px; }}
  .stages a {{ color:#fff; text-decoration:none; background:rgba(255,255,255,.14); padding:6px 14px; border-radius:999px; font-size:14px; }}
  .stages a:hover {{ background:rgba(255,255,255,.26); }}
  main {{ padding:10px 24px 40px; }}
  section {{ margin-top:30px; }}
  h2 {{ font-size:21px; margin:0 0 14px; color:var(--brand); }}
  h2 span {{ font-weight:400; color:var(--mute); font-size:16px; margin-left:6px; }}
  .grid {{ display:grid; grid-template-columns:repeat(auto-fill,minmax(310px,1fr)); gap:16px; }}
  .card {{ background:#fff; border:1px solid var(--line); border-radius:14px; padding:18px 18px 16px; display:flex;
           flex-direction:column; box-shadow:0 1px 2px rgba(0,0,0,.04); transition:box-shadow .15s, transform .15s; }}
  .card:hover {{ box-shadow:0 8px 24px rgba(31,56,100,.12); transform:translateY(-2px); }}
  .card.off {{ opacity:.75; }}
  .card h3 {{ margin:8px 0 6px; font-size:17px; }}
  .card p {{ margin:0 0 12px; color:#475569; font-size:14px; line-height:1.5; flex:1; }}
  .tag {{ font-size:11.5px; background:#eef2ff; color:#3730a3; padding:3px 9px; border-radius:999px; }}
  .tag.db {{ background:#ecfdf5; color:#047857; }}
  .prog {{ font-family:ui-monospace,Menlo,monospace; font-size:12px; color:var(--mute); margin-bottom:12px; }}
  .acts {{ display:flex; align-items:center; justify-content:space-between; gap:10px; }}
  .btn {{ background:var(--accent); color:#fff; text-decoration:none; padding:8px 14px; border-radius:8px; font-size:14px; font-weight:600; }}
  .btn:hover {{ background:#1d4ed8; }}
  .code {{ color:var(--accent); text-decoration:none; font-size:13px; }}
  .missing {{ color:#b45309; font-size:13px; }}
  .others {{ background:#fff; border:1px solid var(--line); border-radius:14px; padding:6px 20px; }}
  .others li {{ margin:10px 0; color:#475569; font-size:14px; }}
  .others a {{ text-decoration:none; margin-right:6px; }}
  footer {{ color:var(--mute); font-size:13px; text-align:center; padding:10px 24px 30px; }}
</style></head>
<body>
<header><div class="wrap">
  <h1>Car Dealer Sales Analytics</h1>
  <p>Reports built from the dealership's sales data with Python: from what happened, to why it happened,
     what is likely to happen next and what to do about it. Every report is interactive.</p>
  <div class="stages">{''.join(f'<a href="#s{i}">{html.escape(s)}</a>' for i, (s, _, _) in enumerate(REPORTS))}</div>
</div></header>
<main class="wrap">
{''.join(sections[i].replace('<section>', f'<section id="s{i}">', 1) for i in range(len(sections)))}
<section><h2>Other programs <span>run on your own computer</span></h2>
<ul class="others">{others}</ul></section>
</main>
<footer>Built {when} · {built} of {total} reports available</footer>
</body></html>"""


def main():
    if OUT.exists():
        shutil.rmtree(OUT)
    (OUT / "code").mkdir(parents=True)
    results = {}
    for _, _, items in REPORTS:
        for title, program, produced, page, _, needs in items:
            work, err, printed = run_program(program)
            if err is None and not (work / produced).exists():
                err = f"{produced} was not created"
            if err is None and needs == "console":
                # this program prints its tables in the Terminal: show them on the page above the chart
                tables = printed.split("Chart saved to")[0].strip()
                page_html = (work / produced).read_text(encoding="utf-8")
                block = ('<div style="font-family:-apple-system,Segoe UI,sans-serif;max-width:900px;margin:18px auto;'
                         'padding:0 16px"><a href="index.html" style="color:#2563eb;text-decoration:none">← All reports</a>'
                         '<h1 style="color:#1f3864;font-size:24px">Sales by make and type</h1>'
                         '<pre style="background:#f5f7fb;border:1px solid #e2e8f0;border-radius:10px;padding:14px;'
                         'font-size:13px;overflow:auto">' + html.escape(tables) + '</pre></div>')
                i = page_html.find("<body>")
                page_html = page_html[:i + 6] + block + page_html[i + 6:] if i >= 0 else block + page_html
                (OUT / page).write_text(page_html, encoding="utf-8")
            elif err is None:
                shutil.copy2(work / produced, OUT / page)
            else:
                print(f"!!! {title} ({program}) was NOT built: {err}")
            results[program] = err
            shutil.rmtree(work, ignore_errors=True)
            (OUT / "code" / code_name(program)).write_text(code_page(program), encoding="utf-8")
    for program, _ in OTHER_PROGRAMS:
        (OUT / "code" / code_name(program)).write_text(code_page(program), encoding="utf-8")
    (OUT / "index.html").write_text(landing_page(results), encoding="utf-8")
    ok = sum(1 for e in results.values() if e is None)
    missing = [p for p, e in results.items() if e and "not in the repository" in e]
    if missing:
        print("\nMISSING FROM THE REPOSITORY (upload these to GitHub): " + ", ".join(missing))
    print(f"\nSite written to {OUT}: {ok} of {len(results)} reports built.")
    if ok == 0:
        sys.exit("No report could be built.")


if __name__ == "__main__":
    main()
