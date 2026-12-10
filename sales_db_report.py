"""
Car dealer sales: "WHY?" analysis report with an AI analyst - reading from the DATABASE.

Same report as sales_why_report.py, but the sales come from the ClickHouse database (car_sales.sales_detail)
that load_sales_to_db.py fills from the Excel file. Load first, then analyse:

    python3 load_sales_to_db.py          # Excel -> ClickHouse (re-run whenever the Excel changes)
    python3 sales_db_report.py           # ClickHouse -> sales_db_report.html

You can also skip the first step: if car_dealer_sales.xlsx (next to this script, or --excel FILE) is not in
the database yet, or has changed since it was loaded, this script runs load_sales_to_db.py for you first.
Use --no-autoload to turn that off.

ClickHouse connection: a server on this Mac by default (localhost:8123, user "default", no password).
For another server or ClickHouse Cloud set CLICKHOUSE_HOST, CLICKHOUSE_PORT, CLICKHOUSE_USER,
CLICKHOUSE_PASSWORD and CLICKHOUSE_SECURE=1 (same settings as load_sales_to_db.py).

Everything from the diagnostic report, plus two new sections:

  1. Key diagnostic findings, written automatically from the statistics.
  2. "Why?" diagnosis panel (NEW) - pick any make, model, salesperson, payment type or month and the
     report explains why its sales are higher or lower than the others (or than one you choose):
       - ranking of all groups, click a bar to diagnose it
       - the gap split into volume / list price / discount / dealer cost effects
       - which salespeople, months, payment types ... the gap comes from
       - side-by-side profile with significance tests, and the likely reasons in plain English
  3. AI analyst chatbot (Google Gemini) - the "Ask the AI analyst" button on every part of the report opens
     a chat: ask "Why does Toyota outsell BMW?", "Why is the 3 Series so slow?" and follow up. Gemini answers
     from the sales data, the statistics and (if you tick the box) the Why? panel view you are looking at.
  4. Interactive drill-down (variance bridge + click-through drill-down).
  5. Discount vs margin explorer.
  6. Statistical tests (normality, correlation, t-test, Mann-Whitney, ANOVA, Kruskal-Wallis,
     chi-square with permutation p-values, Holm correction).
  7. Multiple regression for margin and gross profit, with residual / influence diagnostics.

How to run (Terminal):
    pip install pandas openpyxl numpy scipy google-genai clickhouse-connect
    python3 load_sales_to_db.py                     # once, and again whenever the Excel file changes

    # Report only (opens in the browser; the AI section shows how to switch it on):
    python3 sales_db_report.py

    # Report + live AI answers (keeps running; press Ctrl+C to stop):
    export GEMINI_API_KEY="your-key"             # your key from https://aistudio.google.com/apikey
    python3 sales_db_report.py --serve

    # Ask one question straight from the Terminal:
    python3 sales_db_report.py --ask "Why is BMW selling so few cars?"

    # Analyse only part of the data:
    python3 sales_db_report.py --start 2026-04-01 --end 2026-09-30
    python3 sales_db_report.py --where "make IN ('Toyota','Ford')"

--where takes a ClickHouse SQL condition on the columns of car_sales.sales_detail
(sale_id, sale_date, salesperson, make, model, vehicle_type, payment, dealer_cost, list_price,
discount, sale_price, gross_profit, margin_pct, discount_pct). It runs read-only.
The API key stays on your computer: the browser talks to this script, and only this script talks to Gemini.
On Vercel the same page is built by build_site.py and the chatbot runs in api/ask.py and api/health.py.
"""
import argparse
import hashlib
import html as htmllib
import json
import math
import os
import re
import subprocess
import sys
import webbrowser
from pathlib import Path

import numpy as np
import pandas as pd
from scipy import stats

ALPHA = 0.05      # significance level used for the "significant / not significant" labels
N_PERM = 5000     # shuffles for the permutation chi-square test
SEED = 42
AI_MODEL = "gemini-flash-latest" # Gemini model that answers (Google's alias for its newest Flash model)
MAX_AI_ROWS = 3000               # sales rows sent to the AI in full (aggregates always cover every row)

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


cli = argparse.ArgumentParser(description="Car sales 'why?' report with an AI analyst.")
cli.add_argument("--database", default=os.environ.get("CLICKHOUSE_DATABASE", "car_sales"), help="ClickHouse database (default: car_sales)")
cli.add_argument("--host", default=os.environ.get("CLICKHOUSE_HOST", "localhost"))
cli.add_argument("--ch-port", type=int, default=int(os.environ.get("CLICKHOUSE_PORT", "0")) or None, help="ClickHouse HTTP(S) port (default 8123, or 8443 with --secure)")
cli.add_argument("--user", default=os.environ.get("CLICKHOUSE_USER", "default"))
cli.add_argument("--secure", action="store_true", default=os.environ.get("CLICKHOUSE_SECURE", "") in ("1", "true", "yes"), help="use HTTPS (ClickHouse Cloud)")
cli.add_argument("--start", help="only sales on or after this date (YYYY-MM-DD)")
cli.add_argument("--end", help="only sales on or before this date (YYYY-MM-DD)")
cli.add_argument("--where", help="extra SQL filter on the sales_detail view, e.g. \"payment = 'Cash'\"")
cli.add_argument("--serve", action="store_true", help="serve the report locally and answer chatbot questions with Gemini")
cli.add_argument("--port", type=int, default=int(os.environ.get("PORT", 8765)), help="port for --serve (default 8765)")
cli.add_argument("--ask", metavar="QUESTION", help="ask Gemini one question about the data and print the answer")
cli.add_argument("--model", default=AI_MODEL, help=f"Gemini model id (default {AI_MODEL})")
cli.add_argument("--no-open", action="store_true", help="do not open the browser")
cli.add_argument("--excel", help="Excel file to keep the database in step with (default: car_dealer_sales.xlsx "
                                 "next to this script or in ~/Downloads)")
cli.add_argument("--no-autoload", action="store_true",
                 help="do not run load_sales_to_db.py, even if the Excel file is not in the database yet")
args = cli.parse_args()
args.host, args.ch_port, args.secure = clean_host(args.host, args.ch_port, args.secure)
AI_MODEL = args.model

# ----------------------------------------------------------------------------
# 1. READ THE SALES FROM THE DATABASE
# ----------------------------------------------------------------------------
folder = Path(__file__).resolve().parent
try:
    import clickhouse_connect
except ImportError:
    sys.exit("The ClickHouse client is not installed. Run:  pip install clickhouse-connect")
if not args.database.replace("_", "").isalnum():
    sys.exit("The database name may only contain letters, digits and _")

conditions, params = [], {}
if args.start:
    conditions.append("sale_date >= {start:Date}")
    params["start"] = args.start
if args.end:
    conditions.append("sale_date <= {end:Date}")
    params["end"] = args.end
if args.where:
    conditions.append(f"({args.where})")
query = (f"SELECT sale_id, sale_date, salesperson, make, model, vehicle_type, payment, dealer_cost, list_price, "
         f"discount, sale_price, gross_profit FROM {args.database}.sales_detail"
         + (" WHERE " + " AND ".join(conditions) if conditions else "") + " ORDER BY sale_date, sale_id")

try:
    ch = clickhouse_connect.get_client(host=args.host, port=args.ch_port, username=args.user,
                                       password=os.environ.get("CLICKHOUSE_PASSWORD", ""), secure=args.secure)
except Exception as e:
    sys.exit(f"Could not connect to ClickHouse at {args.host}: {e}\n"
             "Is the server running? (On this Mac:  clickhouse server  in another Terminal window.)")


def excel_in_database(client, sha):
    """True if load_sales_to_db.py has already loaded exactly this version of the Excel file and sales exist."""
    try:
        seen = client.query(f"SELECT count() FROM {args.database}.load_log WHERE file_sha256 = {{h:String}}",
                            parameters={"h": sha}).result_rows[0][0]
        held = client.query(f"SELECT count() FROM {args.database}.sales_detail").result_rows[0][0]
        return seen > 0 and held > 0
    except Exception:
        return False        # no database / tables yet, or made before fingerprints were recorded


# Keep the database in step with the Excel file: load it first if this version of the file is not in it yet
if args.excel:
    excel_file = Path(args.excel).expanduser()
else:
    excel_file = next((p for p in [folder / "car_dealer_sales.xlsx", Path.home() / "Downloads" / "car_dealer_sales.xlsx"]
                       if p.exists()), folder / "car_dealer_sales.xlsx")
loader = folder / "load_sales_to_db.py"
if args.no_autoload:
    pass
elif not excel_file.exists():
    print(f"Note: {excel_file.name} not found, so the database is used as it is (no automatic load).")
elif excel_in_database(ch, hashlib.sha256(excel_file.read_bytes()).hexdigest()):
    print(f"{excel_file.name} is already in the database.")
elif not loader.exists():
    print(f"Note: {excel_file.name} is not in the database yet, but {loader.name} is not next to this script, "
          "so it cannot be loaded automatically.")
else:
    print(f"{excel_file.name} is not in the database yet (or has changed): running {loader.name} ...\n", flush=True)
    cmd = [sys.executable, str(loader), "--excel", str(excel_file), "--database", args.database,
           "--host", args.host, "--user", args.user]          # the password is passed on through CLICKHOUSE_PASSWORD
    if args.ch_port:
        cmd += ["--port", str(args.ch_port)]
    if args.secure:
        cmd.append("--secure")
    result = subprocess.run(cmd)
    if result.returncode != 0:
        print(f"\nWARNING: {loader.name} failed (see above). The report uses whatever is already in the database.\n"
              "(If ClickHouse runs with a read-only user, load the Excel file with a user that may write.)\n")
    else:
        print()

try:
    src = ch.query_df(query, parameters=params, settings={"readonly": 2})   # the report never changes the data
    last_load = ch.query(f"SELECT loaded_at, source_file FROM {args.database}.load_log "
                         f"ORDER BY loaded_at DESC LIMIT 1").result_rows
    last_load = last_load[0] if last_load else None
except Exception as e:
    sys.exit(f"Could not read the sales from ClickHouse: {e}\n"
             "(Did you run  python3 load_sales_to_db.py  first? Is the --where filter valid SQL?)")
finally:
    ch.close()
db_label = f"ClickHouse {args.host}, {args.database}.sales_detail"
filter_parts = ([f"from {args.start}"] if args.start else []) + ([f"to {args.end}"] if args.end else []) \
    + ([f"where {args.where}"] if args.where else [])
filter_text = ", ".join(filter_parts) if filter_parts else "all sales"
print(f"Read {len(src)} sales from {db_label} ({filter_text})"
      + (f"; last loaded {last_load[0]:%Y-%m-%d %H:%M} from {Path(last_load[1]).name}" if last_load else ""))
if len(src) < 10:
    sys.exit("Fewer than 10 sales match: too few for the statistics in this report. Widen the filter.")

df = pd.DataFrame({
    "id": src["sale_id"].astype(str),
    "date": pd.to_datetime(src["sale_date"]),
    "person": src["salesperson"].astype(str),
    "make": src["make"].astype(str),
    "model": src["model"].astype(str),
    "type": src["vehicle_type"].astype(str),
    "pay": src["payment"].astype(str),
    "cost": src["dealer_cost"].astype(float),
    "list": src["list_price"].astype(float),
    "disc": src["discount"].astype(float),
    "sale": src["sale_price"].astype(float),
    "profit": src["gross_profit"].astype(float),
})
df["vehicle"] = df["make"] + " " + df["model"]
df["margin"] = df["profit"] / df["sale"] * 100        # margin as % of sale price
df["discPct"] = df["disc"] / df["list"] * 100         # discount as % of list price
df["ym"] = df["date"].dt.year * 100 + df["date"].dt.month
n = len(df)

VAR_LABEL = {
    "margin": "Margin (%)", "profit": "Gross profit ($)", "discPct": "Discount (% of list)",
    "sale": "Sale price ($)", "list": "List price ($)", "disc": "Discount ($)",
}
DIM_LABEL = {"make": "Make", "person": "Salesperson", "pay": "Payment method", "type": "Type (new / used)"}


# ----------------------------------------------------------------------------
# 2. SMALL HELPERS
# ----------------------------------------------------------------------------
def clean(o):
    """Convert numpy types to plain Python and NaN/inf to None so the data can be written as JSON."""
    if isinstance(o, dict):
        return {str(k): clean(v) for k, v in o.items()}
    if isinstance(o, (list, tuple)):
        return [clean(v) for v in o]
    if isinstance(o, np.bool_):
        return bool(o)
    if isinstance(o, np.integer):
        return int(o)
    if isinstance(o, (np.floating, float)):
        f = float(o)
        return f if math.isfinite(f) else None
    return o


def esc(s):
    return htmllib.escape(str(s))


def money(v):
    return f"${v:,.0f}"


def smoney(v):
    return ("+" if v >= 0 else "-") + f"${abs(v):,.0f}"


def pfmt(p):
    return "&lt; 0.001" if p < 0.001 else f"{p:.3f}"


def peq(p):
    """HTML-safe 'p = 0.034' or 'p < 0.001'."""
    return "p &lt; 0.001" if p < 0.001 else f"p = {p:.3f}"


def size_label(kind, v):
    """Rule-of-thumb wording for effect sizes."""
    a = abs(v)
    lo, mid, hi = {"r": (0.1, 0.3, 0.5), "d": (0.2, 0.5, 0.8),
                   "eta": (0.01, 0.06, 0.14), "v": (0.1, 0.3, 0.5)}[kind]
    if a < lo:
        return "negligible"
    if a < mid:
        return "small"
    if a < hi:
        return "medium"
    return "large"


def holm(pvals):
    """Holm step-down adjustment: controls the chance of any false positive across many tests."""
    m = len(pvals)
    order = np.argsort(pvals)
    adj = np.empty(m)
    running = 0.0
    for rank, idx in enumerate(order):
        running = max(running, min(1.0, (m - rank) * pvals[idx]))
        adj[idx] = running
    return adj


# ----------------------------------------------------------------------------
# 3. STATISTICAL TESTS
# ----------------------------------------------------------------------------
# 3a. Normality (decides whether to trust t-test / ANOVA or the rank-based versions)
normality = []
for v in ["margin", "profit", "discPct", "sale"]:
    w, p = stats.shapiro(df[v])
    normality.append({"var": v, "label": VAR_LABEL[v], "n": n, "W": w, "p": p})

# 3b. Correlations
corr_rows = []
zcrit = stats.norm.ppf(0.975)
for x, y in [("discPct", "margin"), ("disc", "profit"), ("list", "profit"),
             ("list", "margin"), ("discPct", "list"), ("sale", "profit")]:
    r, p = stats.pearsonr(df[x], df[y])
    rho, prho = stats.spearmanr(df[x], df[y])
    z, se = np.arctanh(r), 1 / np.sqrt(n - 3)
    corr_rows.append({
        "x": x, "y": y, "label": f"{VAR_LABEL[x]} vs {VAR_LABEL[y]}", "n": n,
        "r": r, "lo": np.tanh(z - zcrit * se), "hi": np.tanh(z + zcrit * se), "p": p,
        "rho": rho, "prho": prho, "size": size_label("r", r),
    })

# 3c. New vs used (Welch t-test = does not assume equal variances; Mann-Whitney = rank-based)
levels = sorted(df["type"].unique())
twogroup = {"levels": levels, "rows": []}
if len(levels) == 2:
    ga, gb = df[df["type"] == levels[0]], df[df["type"] == levels[1]]
    for v in ["margin", "profit", "discPct", "sale"]:
        a, b = ga[v].to_numpy(), gb[v].to_numpy()
        t, p = stats.ttest_ind(a, b, equal_var=False)
        n1, n2, v1, v2 = len(a), len(b), a.var(ddof=1), b.var(ddof=1)
        se = math.sqrt(v1 / n1 + v2 / n2)
        dfw = se ** 4 / ((v1 / n1) ** 2 / (n1 - 1) + (v2 / n2) ** 2 / (n2 - 1))
        tc = stats.t.ppf(0.975, dfw)
        diff = a.mean() - b.mean()
        sp = math.sqrt(((n1 - 1) * v1 + (n2 - 1) * v2) / (n1 + n2 - 2))
        u, pu = stats.mannwhitneyu(a, b, alternative="two-sided")
        d = diff / sp if sp else float("nan")
        twogroup["rows"].append({
            "var": v, "label": VAR_LABEL[v], "n1": n1, "n2": n2, "m1": a.mean(), "m2": b.mean(),
            "diff": diff, "lo": diff - tc * se, "hi": diff + tc * se, "t": t, "df": dfw, "p": p,
            "d": d, "dsize": size_label("d", d), "u": u, "pu": pu,
        })

# 3d. Differences between several groups (ANOVA = means; Kruskal-Wallis = ranks)
multigroup = []
for v in ["margin", "profit", "discPct"]:
    for dim in ["make", "person", "pay"]:
        groups = [g[v].to_numpy() for _, g in df.groupby(dim)]
        if len(groups) < 2:              # a filter left only one group: nothing to compare
            continue
        f, p = stats.f_oneway(*groups)
        h, pk = stats.kruskal(*groups)
        grand = df[v].mean()
        ssb = sum(len(g) * (g.mean() - grand) ** 2 for g in groups)
        sst = float(((df[v] - grand) ** 2).sum())
        eta2 = ssb / sst if sst else float("nan")
        multigroup.append({
            "var": v, "label": VAR_LABEL[v], "dim": dim, "dimLabel": DIM_LABEL[dim], "k": len(groups),
            "F": f, "p": p, "H": h, "pk": pk, "eta2": eta2, "size": size_label("eta", eta2),
        })


# 3e. Associations between categories (chi-square + permutation test for small counts)
def chi_square_row(a_col, b_col):
    a_codes = pd.factorize(df[a_col], sort=True)[0]
    b_codes = pd.factorize(df[b_col], sort=True)[0]
    r, c = a_codes.max() + 1, b_codes.max() + 1
    obs = np.bincount(a_codes * c + b_codes, minlength=r * c).reshape(r, c).astype(float)
    exp = obs.sum(1, keepdims=True) * obs.sum(0, keepdims=True) / obs.sum()
    chi2 = float(((obs - exp) ** 2 / exp).sum())
    dof = (r - 1) * (c - 1)
    p = float(stats.chi2.sf(chi2, dof))
    rng = np.random.default_rng(SEED)
    hits = 0
    for _ in range(N_PERM):
        perm = np.bincount(a_codes * c + rng.permutation(b_codes), minlength=r * c).reshape(r, c)
        if ((perm - exp) ** 2 / exp).sum() >= chi2 - 1e-9:
            hits += 1
    pperm = (hits + 1) / (N_PERM + 1)
    v = math.sqrt(chi2 / (obs.sum() * min(r - 1, c - 1)))
    return {
        "a": a_col, "b": b_col, "label": f"{DIM_LABEL[a_col]} x {DIM_LABEL[b_col]}",
        "chi2": chi2, "dof": dof, "p": p, "pperm": pperm, "v": v, "vsize": size_label("v", v),
        "pctLow": float((exp < 5).mean() * 100), "r": int(r), "c": int(c),
    }


chi_rows = [chi_square_row(a, b) for a, b in
            [("pay", "person"), ("pay", "type"), ("make", "type"), ("person", "type"), ("person", "make")]
            if df[a].nunique() > 1 and df[b].nunique() > 1]

# 3f. Multiple-testing correction across every test above (one headline p-value per test)
primary = []
for r in corr_rows:
    primary.append((f"Correlation: {r['label']}", "Correlation (Pearson)", r["p"]))
for r in twogroup["rows"]:
    primary.append((f"{levels[0]} vs {levels[1]}: {r['label']}", "Two groups (Welch t)", r["p"]))
for r in multigroup:
    primary.append((f"{r['label']} by {r['dimLabel'].lower()}", "Several groups (ANOVA)", r["p"]))
for r in chi_rows:
    primary.append((f"Association: {r['label']}", "Categories (chi-square, permutation p)", r["pperm"]))
adj = holm(np.array([p for _, _, p in primary]))
holm_rows = sorted(
    [{"name": nm, "family": fam, "p": p, "adj": float(a)} for (nm, fam, p), a in zip(primary, adj)],
    key=lambda r: r["p"])
holm_adj = {r["name"]: r["adj"] for r in holm_rows}


def hadj(name):
    """Short text giving the Holm-adjusted p-value for a test (empty if unknown)."""
    a = holm_adj.get(name)
    return "" if a is None else f"; Holm-adjusted {peq(a)}"


n_tests = len(primary)
n_sig_raw = sum(r["p"] < ALPHA for r in holm_rows)
n_sig_holm = sum(r["adj"] < ALPHA for r in holm_rows)


# ----------------------------------------------------------------------------
# 4. REGRESSION (ordinary least squares, written out with numpy so every step is visible)
# ----------------------------------------------------------------------------
def ols(y, X):
    nobs, k = X.shape
    xtx_inv = np.linalg.inv(X.T @ X)
    beta = xtx_inv @ (X.T @ y)
    fitted = X @ beta
    resid = y - fitted
    rss = float(resid @ resid)
    dof = nobs - k
    sigma2 = rss / dof
    se = np.sqrt(np.diag(xtx_inv) * sigma2)
    tvals = beta / se
    pvals = 2 * stats.t.sf(np.abs(tvals), dof)
    tcrit = stats.t.ppf(0.975, dof)
    tss = float(((y - y.mean()) ** 2).sum())
    r2 = 1 - rss / tss
    fstat = ((tss - rss) / (k - 1)) / sigma2
    hat = np.einsum("ij,jk,ik->i", X, xtx_inv, X)          # leverage of each sale
    with np.errstate(divide="ignore", invalid="ignore"):
        stud = resid / np.sqrt(sigma2 * (1 - hat))          # standardised residuals
        cook = (resid ** 2 / (k * sigma2)) * hat / (1 - hat) ** 2   # Cook's distance (influence)
    # Breusch-Pagan: are the residuals' sizes related to the predictors (unequal spread)?
    e2 = resid ** 2
    coef2, *_ = np.linalg.lstsq(X, e2, rcond=None)
    r2_bp = 1 - ((e2 - X @ coef2) ** 2).sum() / ((e2 - e2.mean()) ** 2).sum()
    return {
        "beta": beta, "se": se, "t": tvals, "p": pvals, "lo": beta - tcrit * se, "hi": beta + tcrit * se,
        "fitted": fitted, "resid": resid, "stud": stud, "cook": cook, "sigma": math.sqrt(sigma2),
        "r2": r2, "adj": 1 - (1 - r2) * (nobs - 1) / dof, "F": fstat, "Fp": float(stats.f.sf(fstat, k - 1, dof)),
        "dof": dof, "bp_lm": nobs * r2_bp, "bp_p": float(stats.chi2.sf(nobs * r2_bp, k - 1)),
    }


def vifs(X):
    """Variance inflation factor: how much a predictor is explained by the other predictors."""
    out = [None]
    for j in range(1, X.shape[1]):
        others = np.delete(X, j, axis=1)
        coef, *_ = np.linalg.lstsq(others, X[:, j], rcond=None)
        res = X[:, j] - others @ coef
        ss_tot = ((X[:, j] - X[:, j].mean()) ** 2).sum()
        r2 = 1 - (res @ res) / ss_tot
        out.append(1 / (1 - r2) if r2 < 1 else float("inf"))
    return out


def reference_level(col):
    counts = df[col].value_counts()
    return sorted(counts[counts == counts.max()].index)[0]


# Build the design matrix: intercept + discount % + list price + dummy variables
# (each dummy compares one category with the most common category of that factor).
names, kinds, cols = ["Intercept"], ["const"], [np.ones(n)]
names.append("Discount (% of list price)")
kinds.append("num")
cols.append(df["discPct"].to_numpy())
names.append("List price ($ thousands)")
kinds.append("num")
cols.append((df["list"] / 1000).to_numpy())
for dim, label in [("type", "Type"), ("pay", "Payment"), ("make", "Make"), ("person", "Salesperson")]:
    ref = reference_level(dim)
    for lvl in sorted(df[dim].unique()):
        if lvl != ref:
            names.append(f"{label}: {lvl} (vs {ref})")
            kinds.append("dummy")
            cols.append((df[dim] == lvl).astype(float).to_numpy())
X = np.column_stack(cols)
vif_values = vifs(X)

MODEL_SPECS = [
    ("margin", "Margin (%)", df["margin"].to_numpy(), "percentage points of margin"),
    ("profit", "Gross profit ($)", df["profit"].to_numpy(), "dollars of gross profit"),
]
models = []
for key, title, y, unit in MODEL_SPECS:
    fit = ols(y, X)
    sd_y = y.std(ddof=1)
    coefs = []
    for j, nm in enumerate(names):
        std_beta = (fit["beta"][j] * X[:, j].std(ddof=1) / sd_y) if kinds[j] == "num" else None
        coefs.append({"name": nm, "kind": kinds[j], "coef": fit["beta"][j], "se": fit["se"][j], "t": fit["t"][j],
                      "p": fit["p"][j], "lo": fit["lo"][j], "hi": fit["hi"][j], "stdBeta": std_beta,
                      "vif": vif_values[j]})

    def effect(v, key=key):
        return f"{v:+.2f} percentage points of margin" if key == "margin" else f"{smoney(v)} of gross profit"

    notes = []
    for j, c in enumerate(coefs[1:], start=1):
        if c["p"] < ALPHA:
            if c["name"].startswith("Discount"):
                who = "Each extra percentage point of discount"
            elif c["name"].startswith("List price"):
                who = "Each extra $1,000 of list price"
            else:
                who = c["name"]
            notes.append(f"<b>{esc(who)}</b>: {effect(c['coef'])} "
                         f"(95% CI {effect(c['lo']).split(' ')[0]} to {effect(c['hi']).split(' ')[0]}, {peq(c['p'])}).")
    if not notes:
        notes.append("No individual predictor is statistically significant at the 5% level.")
    notes.insert(0, f"The model explains <b>{fit['r2']:.0%}</b> of the variation in {esc(title.lower())} "
                    f"(adjusted R&sup2; {fit['adj']:.0%}; overall F-test {peq(fit['Fp'])}). "
                    f"It uses {len(names)} parameters for {n} sales (about {n / len(names):.1f} sales per parameter), "
                    f"so coefficients for small groups are imprecise.")
    order = np.argsort(-np.nan_to_num(fit["cook"]))
    thresh = 4 / n
    influential = [{"id": df["id"][i], "cook": fit["cook"][i], "stud": fit["stud"][i]}
                   for i in order[:8] if fit["cook"][i] > thresh]
    w, pw = stats.shapiro(fit["resid"])
    models.append({
        "key": key, "title": title, "unit": unit, "n": n, "k": len(names), "dof": fit["dof"],
        "r2": fit["r2"], "adj": fit["adj"], "F": fit["F"], "Fp": fit["Fp"], "sigma": fit["sigma"],
        "bp": {"lm": fit["bp_lm"], "p": fit["bp_p"]}, "shapiro": {"W": w, "p": pw},
        "maxVif": max(v for v in vif_values[1:] if v is not None and math.isfinite(v)),
        "coefs": coefs, "notes": notes, "influential": influential, "cookThreshold": thresh,
        "points": [{"id": df["id"][i], "y": y[i], "fitted": fit["fitted"][i], "resid": fit["resid"][i],
                    "stud": fit["stud"][i], "cook": fit["cook"][i]} for i in range(n)],
    })

# ----------------------------------------------------------------------------
# 5. AUTOMATIC FINDINGS (text is built from the numbers above, nothing is hard-coded)
# ----------------------------------------------------------------------------
months = sorted(int(m) for m in df["ym"].unique())
max_date = df["date"].max()
month_end = max_date + pd.offsets.MonthEnd(0)
partial_ym = int(df.loc[df["date"].idxmax(), "ym"]) if max_date.normalize() < month_end.normalize() else None


def month_name(ym, fmt="%B %Y"):
    return pd.Timestamp(year=ym // 100, month=ym % 100, day=1).strftime(fmt)


rev_by_month = df.groupby("ym")["sale"].sum()
top_ym = int(rev_by_month.idxmax())
base_months = [m for m in months if m != top_ym and m != partial_ym]
findings = []

if base_months:
    def contributions(dim, col="sale"):
        pivot = df.pivot_table(index="ym", columns=dim, values=col, aggfunc="sum",
                               fill_value=0).reindex(months, fill_value=0)
        return (pivot.loc[top_ym] - pivot.loc[base_months].mean()).sort_values(ascending=False)

    total_m = float(rev_by_month[top_ym])
    total_b = float(np.mean([rev_by_month.get(m, 0.0) for m in base_months]))
    units_m = int((df["ym"] == top_ym).sum())
    units_b = float(np.mean([(df["ym"] == m).sum() for m in base_months]))
    per_m, per_b = total_m / units_m, total_b / units_b
    vol_eff, price_eff = (units_m - units_b) * per_b, (per_m - per_b) * units_m
    gap = total_m - total_b
    by_make, by_type = contributions("make"), contributions("type")
    top_makes = ", ".join(f"{esc(k)} ({smoney(v)})" for k, v in by_make.head(2).items())
    top_type = by_type.index[0]
    findings.append(
        f"<b>{month_name(top_ym)} was the standout month.</b> Revenue was {money(total_m)} against an average of "
        f"{money(total_b)} in the other full months ({gap / total_b:+.0%}). "
        f"Volume explains {smoney(vol_eff)} of the {smoney(gap)} gap ({units_m} cars vs about {units_b:.1f} in a "
        f"typical month) and price or mix explains {smoney(price_eff)} (average sale price {money(per_m)} vs "
        f"{money(per_b)}). By make the biggest contributors were {top_makes}; by type, {esc(top_type)} cars "
        f"({smoney(by_type.iloc[0])}). Use the variance bridge below to explore it.")
if partial_ym:
    findings.append(
        f"<b>Data caveat:</b> the data ends on {max_date:%d %B %Y}, so {month_name(partial_ym)} covers only part of "
        f"a month. Its low total is partly just missing days, so it is left out of the \"typical month\" baseline.")

c_dm = next(r for r in corr_rows if (r["x"], r["y"]) == ("discPct", "margin"))
m_margin = next(m for m in models if m["key"] == "margin")
disc_coef = next(c for c in m_margin["coefs"] if c["name"].startswith("Discount"))
if c_dm["p"] < ALPHA:
    findings.append(
        f"<b>Bigger discounts go with thinner margins.</b> Discount % and margin have a {c_dm['size']} "
        f"{'negative' if c_dm['r'] < 0 else 'positive'} correlation (r = {c_dm['r']:.2f}, {peq(c_dm['p'])}"
        f"{hadj('Correlation: ' + c_dm['label'])}). "
        f"In the regression, holding list price, type, payment, make and salesperson constant, each extra "
        f"percentage point of discount is associated with {disc_coef['coef']:+.2f} points of margin "
        f"(95% CI {disc_coef['lo']:+.2f} to {disc_coef['hi']:+.2f}). Try the explorer to see which sales drive this.")
else:
    findings.append(
        f"<b>No clear link between discount and margin.</b> r = {c_dm['r']:.2f} ({peq(c_dm['p'])}), "
        f"so any pattern is within normal variation for {n} sales.")

if twogroup["rows"]:
    sig = [r for r in twogroup["rows"] if r["p"] < ALPHA]
    ns = [r for r in twogroup["rows"] if r["p"] >= ALPHA]
    parts = []
    if sig:
        parts.append("differ significantly in " + ", ".join(
            f"{r['label'].lower()} ({levels[0]} {r['m1']:,.1f} vs {levels[1]} {r['m2']:,.1f}, {peq(r['p'])}"
            f"{hadj(levels[0] + ' vs ' + levels[1] + ': ' + r['label'])})"
            for r in sig))
    if ns:
        parts.append(("but not in " if sig else "do not differ significantly in ") + ", ".join(
            r["label"].lower() for r in ns) + (" (p > 0.05)" if sig else " (all p > 0.05)"))
    findings.append(f"<b>{levels[0]} vs {levels[1]} cars</b> " + " ".join(parts) + ".")

person_sig = [r for r in multigroup if r["dim"] == "person" and r["p"] < ALPHA]
if person_sig:
    findings.append("<b>Salespeople differ</b> in " + ", ".join(
        f"{r['label'].lower()} (ANOVA {peq(r['p'])}{hadj(r['label'] + ' by ' + r['dimLabel'].lower())}, effect {r['size']})"
        for r in person_sig) + ".")
elif any(r["dim"] == "person" for r in multigroup):
    findings.append(
        "<b>No significant differences between salespeople</b> in margin, gross profit or discount % "
        f"(ANOVA p-values {', '.join(pfmt(r['p']) for r in multigroup if r['dim'] == 'person')}). "
        "Apparent gaps in the charts are within what chance alone produces with this many sales.")

other_sig = [r for r in multigroup if r["dim"] != "person" and r["p"] < ALPHA]
if other_sig:
    findings.append("<b>Other group differences:</b> " + "; ".join(
        f"{r['label'].lower()} differs by {r['dimLabel'].lower()} (ANOVA {peq(r['p'])}"
        f"{hadj(r['label'] + ' by ' + r['dimLabel'].lower())}, effect {r['size']})" for r in other_sig) +
        ". The group-means chart in the tests section shows which groups sit apart.")

chi_sig = [r for r in chi_rows if r["pperm"] < ALPHA]
if not chi_rows:
    pass
elif chi_sig:
    findings.append("<b>Categories are linked:</b> " + "; ".join(
        f"{r['label'].lower()} (permutation {peq(r['pperm'])}, Cram&eacute;r's V {r['v']:.2f}, {r['vsize']})"
        for r in chi_sig) + ".")
else:
    findings.append("<b>No significant links between categories</b> such as payment method, make, type and "
                    "salesperson (permutation p-values all above 0.05).")

m_profit = next(m for m in models if m["key"] == "profit")
high_vif = [c["name"] for c in m_margin["coefs"] if c["vif"] is not None and c["vif"] > 5]
findings.append(
    f"<b>Regression fit:</b> the margin model explains {m_margin['r2']:.0%} of the variation "
    f"(adjusted {m_margin['adj']:.0%}) and the gross-profit model {m_profit['r2']:.0%} "
    f"(adjusted {m_profit['adj']:.0%}). The rest comes from things this spreadsheet does not record "
    f"(customer, negotiation, trade-in, stock age)."
    + ("" if not high_vif else
       f" Predictors that overlap strongly with the others (VIF above 5: {', '.join(esc(v) for v in high_vif)}) "
       f"have unstable coefficients, so read them with care."))

infl = m_profit["influential"][:3]
if infl:
    findings.append("<b>Unusual sales:</b> " + ", ".join(esc(i["id"]) for i in infl) +
                    " have high influence on the gross-profit model (Cook's distance above 4/n). "
                    "Check them for data-entry errors or special deals; see the regression section.")

findings.append(
    f"<b>Multiple testing:</b> {n_tests} hypothesis tests were run; {n_sig_raw} are significant at 5% before "
    f"correction and {n_sig_holm} after Holm correction. With this many tests about {n_tests * ALPHA:.1f} "
    f"\"significant\" results would be expected by chance alone, so treat borderline p-values cautiously.")

# ----------------------------------------------------------------------------
# 6. DATA FOR THE BROWSER
# ----------------------------------------------------------------------------
records = []
for r in df.itertuples():
    records.append({
        "id": r.id, "date": r.date.strftime("%Y-%m-%d"), "ym": int(r.ym), "ml": r.date.strftime("%b %y"),
        "mfull": r.date.strftime("%B %Y"), "person": r.person, "make": r.make, "model": r.model,
        "vehicle": r.vehicle, "type": r.type, "pay": r.pay, "cost": r.cost, "list": r.list, "disc": r.disc,
        "sale": r.sale, "profit": r.profit, "margin": r.margin, "discPct": r.discPct,
    })

payload = clean({
    "meta": {"n": n, "minDate": df["date"].min().strftime("%d %b %Y"), "maxDate": max_date.strftime("%d %b %Y"),
             "partialYm": partial_ym, "topYm": top_ym, "alpha": ALPHA, "nTests": n_tests, "nPerm": N_PERM},
    "findings": findings, "normality": normality, "corr": corr_rows, "twogroup": twogroup,
    "multigroup": multigroup, "chi": chi_rows, "holm": holm_rows, "models": models,
})

# "</" must never appear inside a <script> block
records_json = json.dumps(clean(records), separators=(",", ":")).replace("</", "<\\/")
stats_json = json.dumps(payload, separators=(",", ":")).replace("</", "<\\/")


# ----------------------------------------------------------------------------
# 6b. DATA BRIEFING FOR THE AI ANALYST (plain text; every number comes from the data above)
# ----------------------------------------------------------------------------
def plain(s):
    return htmllib.unescape(re.sub(r"<[^>]+>", "", str(s)))


def group_table(dim, label):
    g = df.groupby(dim).agg(units=("id", "size"), revenue=("sale", "sum"), gross_profit=("profit", "sum"),
                            avg_list=("list", "mean"), avg_discount_pct=("discPct", "mean"),
                            profit_per_car=("profit", "mean"), months_with_sales=("ym", "nunique"),
                            salespeople=("person", "nunique"), share_new=("type", lambda s: (s == "New").mean() * 100))
    g["margin_pct"] = g["gross_profit"] / g["revenue"] * 100
    g["share_of_units_pct"] = g["units"] / n * 100
    g = g.sort_values("units", ascending=False)
    cols = ["units", "share_of_units_pct", "revenue", "gross_profit", "margin_pct", "profit_per_car", "avg_list",
            "avg_discount_pct", "share_new", "salespeople", "months_with_sales"]
    out = [f"## By {label} (sorted by units)", label + "," + ",".join(cols)]
    for k, r in g.iterrows():
        vals = []
        for c in cols:
            v = r[c]
            vals.append(f"{v:.1f}" if c.endswith("pct") or c == "share_new" else f"{v:,.0f}".replace(",", ""))
        out.append(f"{k}," + ",".join(vals))
    return "\n".join(out)


def build_ai_context():
    month_list = ", ".join(month_name(m, "%b %Y") for m in months)
    lines = [
        "# Car dealership sales data",
        f"Source: {db_label} ({filter_text}).",
        f"{n} sales from {df['date'].min():%d %b %Y} to {df['date'].max():%d %b %Y} "
        f"({len(months)} months: {month_list}).",
        (f"The last month ({month_name(partial_ym)}) is only partly recorded." if partial_ym else ""),
        "Fields per sale: salesperson, make, model, type (New/Used), payment (Cash/Finance/Lease), dealer cost, "
        "list price, discount ($ and % of list), sale price (= list - discount), gross profit (= sale - cost), "
        "margin (% of sale price).",
        "Not in the data: stock levels / availability, leads or showroom traffic, marketing, customer details, "
        "trade-ins, days in stock, competitor prices.",
        f"Totals: units {n}, revenue ${df['sale'].sum():,.0f}, gross profit ${df['profit'].sum():,.0f}, "
        f"margin {df['profit'].sum() / df['sale'].sum() * 100:.1f}%, average discount {df['discPct'].mean():.2f}% of list.",
        "",
    ]
    for dim, label in [("make", "Make"), ("vehicle", "Model (make + model)"), ("person", "Salesperson"),
                       ("pay", "Payment"), ("type", "Type")]:
        lines += [group_table(dim, label), ""]
    lines.append("## By month")
    lines.append("month,units,revenue,gross_profit,margin_pct,avg_discount_pct")
    for ym, g in df.groupby("ym"):
        lines.append(f"{month_name(int(ym), '%b %Y')},{len(g)},{g['sale'].sum():.0f},{g['profit'].sum():.0f},"
                     f"{g['profit'].sum() / g['sale'].sum() * 100:.1f},{g['discPct'].mean():.2f}")
    for a, b, label in [("make", "ym", "Units: make x month"), ("make", "person", "Units: make x salesperson"),
                        ("vehicle", "person", "Units: model x salesperson"), ("make", "pay", "Units: make x payment"),
                        ("make", "type", "Units: make x type")]:
        pv = pd.crosstab(df[a], df[b])
        if b == "ym":
            pv.columns = [month_name(int(c), "%b") for c in pv.columns]
        lines += ["", f"## {label}", pv.to_csv().strip()]
    lines += ["", "## Automatic findings from the statistics"] + [f"- {plain(f)}" for f in findings]
    lines += ["", "## Hypothesis tests (raw p and Holm-adjusted p, smallest first)"]
    for r in holm_rows[:25]:
        lines.append(f"- {r['name']} [{r['family']}]: p={r['p']:.4f}, Holm p={r['adj']:.4f}")
    for m in models:
        lines += ["", f"## Regression: {m['title']} (R2 {m['r2']:.2f}, adj R2 {m['adj']:.2f}, n={m['n']}, "
                      f"overall p={m['Fp']:.4f})", "term,coefficient,p_value"]
        lines += [f"{c['name']},{c['coef']:.3f},{c['p']:.4f}" for c in m["coefs"]]
    rows = df.sort_values("date")
    shown = rows.head(MAX_AI_ROWS)
    lines += ["", f"## Every sale ({len(shown)} of {n} rows"
                  + (", the rest are left out because of size; use the tables above for totals" if len(shown) < n else "")
                  + ")",
              "id,date,salesperson,make,model,type,payment,cost,list,discount,sale,profit,margin_pct,discount_pct"]
    for r in shown.itertuples():
        lines.append(f"{r.id},{r.date:%Y-%m-%d},{r.person},{r.make},{r.model},{r.type},{r.pay},{r.cost:.0f},"
                     f"{r.list:.0f},{r.disc:.0f},{r.sale:.0f},{r.profit:.0f},{r.margin:.2f},{r.discPct:.2f}")
    return "\n".join(l for l in lines if l is not None)


AI_CONTEXT = build_ai_context()
if n > MAX_AI_ROWS:
    print(f"Note: the AI gets the first {MAX_AI_ROWS} of {n} sales row by row; its summary tables cover all of them.")

AI_SYSTEM = (
    "You are a sales analyst for a car dealership. Answer questions about the dealership's sales using the data "
    "briefing that follows. Questions are usually 'why' questions: why one make, model, salesperson or month "
    "sells more or less than others.\n\n"
    "How to answer:\n"
    "- Start with a one or two sentence direct answer, then the evidence.\n"
    "- Quote specific numbers from the data (units, revenue, profit per car, margin, discount %, list price, "
    "who sold it, which months) and compare them with the relevant average or with the item asked about.\n"
    "- Separate what the data shows from what it suggests. Things the data cannot see (stock availability, demand, "
    "marketing, customer mix) are hypotheses: say so and say what data would confirm them.\n"
    "- Mention when groups are small (a handful of sales), when a difference is not statistically significant, "
    "and that associations are not proof of cause.\n"
    "- When the user asks what to do, give concrete, prioritised actions tied to the evidence.\n"
    "- If the user's message includes a 'diagnosis from the report' block, use it, but check it against the data.\n"
    "- Format in Markdown: short headings or bold lead-ins, bullet points, and a small table when comparing groups. "
    "Aim for roughly 150-300 words unless the user asks for more or less detail.\n"
    "- You are a chatbot inside the report: be conversational. Answer greetings or small talk briefly and say what "
    "you can help with. Use earlier messages in the chat for context (e.g. 'and BMW?' refers back).\n"
    "- Finish every answer with one last line in exactly this form, with nothing after it:\n"
    "<<followups>>first question|second question|third question\n"
    "where the three are short follow-up questions the user might ask next about this data."
)


# ----------------------------------------------------------------------------
# 7. THE REPORT PAGE (HTML + CSS + JavaScript)
# ----------------------------------------------------------------------------
PAGE = r"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Car Dealer Sales - Why? Analysis with AI (database)</title>
<style>
  :root { --ink:#1f2937; --mute:#6b7280; --brand:#1f3864; --accent:#2563eb; --line:#e5e7eb; }
  * { box-sizing: border-box; }
  body { font-family: -apple-system, "Segoe UI", Roboto, Arial, sans-serif; margin:0;
         background:#f3f5f9; color:var(--ink); line-height:1.45; }
  header { background:var(--brand); color:#fff; padding:24px 32px 16px; }
  header h1 { margin:0 0 4px; font-size:25px; }
  header p { margin:0 0 10px; opacity:.85; font-size:14px; }
  nav a { color:#fff; margin-right:18px; font-size:14px; text-decoration:none; border-bottom:1px solid rgba(255,255,255,.5); }
  main { max-width:1300px; margin:0 auto; padding:18px 20px 80px; }
  section { margin-bottom:34px; }
  h2 { border-left:5px solid var(--accent); padding-left:10px; margin:28px 0 12px; }
  h3 { margin:22px 0 6px; }
  h4 { margin:0 0 6px; font-size:16px; }
  .note { margin:0 0 8px; font-size:13px; color:var(--mute); }
  .card { background:#fff; border-radius:10px; padding:14px 16px; box-shadow:0 1px 3px rgba(0,0,0,.08);
          min-width:0; margin-bottom:18px; }
  .grid { display:grid; grid-template-columns:repeat(auto-fit,minmax(480px,1fr)); gap:18px; }
  .grid .card { margin-bottom:0; }
  .controls { display:flex; flex-wrap:wrap; gap:8px 16px; align-items:center; margin:4px 0 10px;
              font-size:13px; color:var(--mute); }
  .controls label { display:inline-flex; gap:5px; align-items:center; }
  select, button.btn, input[type=date] { font:inherit; font-size:13px; padding:4px 8px; border:1px solid #cbd5e1;
          border-radius:6px; background:#fff; color:var(--ink); }
  button.btn { cursor:pointer; }
  button.btn:hover { border-color:var(--accent); color:var(--accent); }
  .chart svg { display:block; max-width:100%; }
  .kpis { display:grid; grid-template-columns:repeat(auto-fit,minmax(170px,1fr)); gap:10px; margin:6px 0 12px; }
  .kpi { background:#f8fafc; border:1px solid var(--line); border-radius:8px; padding:9px 12px; }
  .kpi span { display:block; font-size:11.5px; color:var(--mute); text-transform:uppercase; letter-spacing:.04em; }
  .kpi b { font-size:19px; }
  .kpi small { display:block; color:var(--mute); font-size:12px; }
  .table-wrap { overflow-x:auto; border:1px solid var(--line); border-radius:8px; margin-bottom:10px; background:#fff; }
  table { border-collapse:collapse; width:100%; font-size:13px; }
  th { background:var(--brand); color:#fff; padding:7px 10px; text-align:right; white-space:nowrap; }
  td { padding:6px 10px; text-align:right; border-bottom:1px solid var(--line); white-space:nowrap; }
  th:first-child, td:first-child { text-align:left; }
  th.sortable { cursor:pointer; }
  tr.key td { background:#eef4ff; font-weight:600; }
  tbody tr:hover td { background:#f9fafb; }
  .badge { display:inline-block; padding:1px 9px; border-radius:999px; font-size:12px; font-weight:600; }
  .badge.sig { background:#dcfce7; color:#166534; }
  .badge.ns { background:#f1f5f9; color:#475569; }
  .badge.warn { background:#ffedd5; color:#9a3412; }
  .callout { background:#eff6ff; border-left:4px solid var(--accent); padding:10px 14px; border-radius:6px;
             font-size:14px; margin:10px 0; }
  .callout.warn { background:#fff7ed; border-left-color:#f97316; }
  ul.findings { background:#fff; border-radius:10px; padding:14px 18px 6px 36px; box-shadow:0 1px 3px rgba(0,0,0,.08); margin:0; }
  ul.findings li { margin-bottom:10px; }
  .crumbs { display:flex; flex-wrap:wrap; gap:6px; align-items:center; margin:2px 0 10px; font-size:13px; }
  .crumb { border:1px solid #cbd5e1; background:#fff; border-radius:999px; padding:3px 12px; cursor:pointer; font:inherit; font-size:13px; }
  .crumb:hover { border-color:var(--accent); }
  .crumb.last { background:var(--accent); border-color:var(--accent); color:#fff; }
  .tabs { display:flex; gap:6px; margin:6px 0 12px; }
  .tab { border:1px solid #cbd5e1; background:#fff; padding:7px 16px; border-radius:8px; cursor:pointer; font:inherit; font-size:14px; }
  .tab.on { background:var(--brand); color:#fff; border-color:var(--brand); }
  input[type=range] { vertical-align:middle; }
  #tip { position:fixed; display:none; pointer-events:none; z-index:50; background:#111827; color:#fff;
         font-size:12.5px; padding:7px 10px; border-radius:6px; max-width:300px; box-shadow:0 4px 12px rgba(0,0,0,.25); }
  dl { margin:0; } dt { font-weight:600; margin-top:8px; } dd { margin:0; color:#4b5563; font-size:14px; }
  button.btn.primary { background:var(--accent); color:#fff; border-color:var(--accent); }
  button.btn.primary:hover { background:#1d4ed8; color:#fff; }
  button.btn:disabled { opacity:.5; cursor:default; }
  ul.reasons { margin:4px 0 8px; padding-left:0; list-style:none; }
  ul.reasons li { background:#f8fafc; border:1px solid var(--line); border-left:4px solid #94a3b8; border-radius:6px;
                  padding:8px 12px; margin-bottom:7px; font-size:14px; }
  ul.reasons li.strong { border-left-color:#16a34a; }
  ul.reasons li.some { border-left-color:#f59e0b; }
  ul.reasons li .badge { margin-right:6px; }
  .badge.some { background:#fef3c7; color:#92400e; }
  .badge.weak { background:#f1f5f9; color:#475569; }
  .up { color:#15803d; font-weight:600; } .down { color:#b91c1c; font-weight:600; }
  .chips { display:flex; flex-wrap:wrap; gap:6px; margin:4px 0 12px; }
  .chip { border:1px solid #cbd5e1; background:#fff; border-radius:999px; padding:4px 12px; cursor:pointer; font:inherit; font-size:13px; }
  .chip:hover { border-color:var(--accent); color:var(--accent); }
  .ai-log { display:flex; flex-direction:column; gap:10px; margin-bottom:12px; }
  .msg { border-radius:10px; padding:10px 14px; font-size:14px; max-width:100%; overflow-x:auto; }
  .msg.user { background:#eef4ff; align-self:flex-end; max-width:80%; white-space:pre-wrap; }
  .msg.ai { background:#f8fafc; border:1px solid var(--line); }
  .msg.ai h1, .msg.ai h2, .msg.ai h3, .msg.ai h4 { font-size:15px; margin:12px 0 4px; border:0; padding:0; }
  .msg.ai p { margin:6px 0; } .msg.ai ul, .msg.ai ol { margin:6px 0; padding-left:22px; }
  .msg.ai table { width:auto; margin:6px 0; } .msg.ai th { padding:4px 8px; } .msg.ai td { padding:4px 8px; }
  .msg.ai code { background:#eef2f7; padding:1px 4px; border-radius:4px; }
  .msg .who { font-size:11.5px; color:var(--mute); text-transform:uppercase; letter-spacing:.04em; margin-bottom:4px; }
  .ai-input { display:flex; gap:10px; align-items:flex-start; }
  .ai-input textarea { flex:1; font:inherit; font-size:14px; padding:8px 10px; border:1px solid #cbd5e1; border-radius:8px; resize:vertical; }
  .ai-buttons { display:flex; flex-direction:column; gap:6px; }
  .typing::after { content:"▍"; animation:blink 1s steps(1) infinite; }
  @keyframes blink { 50% { opacity:0; } }
  /* ---------- AI chatbot ---------- */
  #cb-launch { position:fixed; right:22px; bottom:22px; z-index:60; display:flex; align-items:center; gap:9px; background:var(--brand);
               color:#fff; border:0; border-radius:999px; padding:13px 20px; font:inherit; font-size:15px; font-weight:600;
               box-shadow:0 8px 24px rgba(31,56,100,.35); cursor:pointer; }
  #cb-launch:hover { background:#16294a; }
  #cb-launch .cb-spark { font-size:17px; color:#93c5fd; }
  .cb-dot { width:9px; height:9px; border-radius:50%; background:#94a3b8; display:inline-block; }
  .cb-dot.on { background:#22c55e; box-shadow:0 0 0 3px rgba(34,197,94,.25); }
  #cb-panel { position:fixed; right:22px; bottom:22px; z-index:61; width:430px; height:min(660px, calc(100vh - 44px)); display:none;
              flex-direction:column; background:#fff; border-radius:16px; box-shadow:0 16px 48px rgba(0,0,0,.28); overflow:hidden; }
  #cb-panel.open { display:flex; }
  #cb-panel.big { width:min(900px, calc(100vw - 44px)); height:calc(100vh - 44px); }
  .cb-head { background:var(--brand); color:#fff; padding:11px 12px 11px 14px; display:flex; align-items:center; gap:10px; }
  .cb-head .cb-avatar { background:#fff; color:#4f46e5; }
  .cb-title b { display:block; font-size:15px; }
  .cb-title span { font-size:12px; opacity:.85; }
  .cb-head button { background:transparent; border:0; color:#fff; font-size:17px; cursor:pointer; padding:4px 8px; border-radius:6px; }
  .cb-head button:hover { background:rgba(255,255,255,.16); }
  .cb-msgs { flex:1; overflow-y:auto; padding:14px 14px 6px; background:#f5f7fb; display:flex; flex-direction:column; gap:10px; }
  .cb-row { display:flex; gap:8px; align-items:flex-end; }
  .cb-row.user { justify-content:flex-end; }
  .cb-avatar { width:30px; height:30px; border-radius:50%; background:linear-gradient(135deg,#4285f4,#9b72cb); color:#fff;
               font-size:14px; display:flex; align-items:center; justify-content:center; flex:none; }
  .cb-col { max-width:86%; display:flex; flex-direction:column; min-width:0; }
  .cb-row.user .cb-col { align-items:flex-end; max-width:80%; }
  .cb-bubble { padding:9px 13px; border-radius:16px; font-size:14px; line-height:1.48; overflow-x:auto; }
  .cb-row.bot .cb-bubble { background:#fff; border:1px solid var(--line); border-bottom-left-radius:4px; }
  .cb-row.user .cb-bubble { background:var(--accent); color:#fff; border-bottom-right-radius:4px; white-space:pre-wrap; }
  .cb-row.err .cb-bubble { background:#fff7ed; border-color:#fdba74; }
  .cb-bubble h1, .cb-bubble h2, .cb-bubble h3, .cb-bubble h4 { font-size:14.5px; margin:10px 0 4px; border:0; padding:0; }
  .cb-bubble p { margin:5px 0; }
  .cb-bubble ul, .cb-bubble ol { margin:5px 0; padding-left:20px; }
  .cb-bubble li { margin-bottom:3px; }
  .cb-bubble .table-wrap { margin:6px 0; }
  .cb-bubble th, .cb-bubble td { padding:4px 8px; font-size:12.5px; }
  .cb-bubble code { background:#eef2f7; padding:1px 4px; border-radius:4px; font-size:12.5px; }
  .cb-bubble pre { background:#eef2f7; padding:8px; border-radius:6px; overflow-x:auto; }
  .cb-meta { font-size:11px; color:var(--mute); margin:3px 6px 0; min-height:13px; }
  .cb-meta button { border:0; background:none; color:var(--accent); cursor:pointer; font-size:11px; padding:0 0 0 8px; }
  .cb-ctxnote { font-size:11.5px; opacity:.85; margin-top:4px; }
  .cb-ups { display:flex; flex-wrap:wrap; gap:6px; margin:0 0 2px 38px; }
  .cb-ups button { border:1px solid #c7d2fe; background:#fff; color:#3730a3; border-radius:999px; padding:5px 11px; cursor:pointer;
                   font:inherit; font-size:12.5px; text-align:left; }
  .cb-ups button:hover { background:#eef2ff; }
  .cb-typing span { width:7px; height:7px; border-radius:50%; background:#94a3b8; display:inline-block; margin:0 2px;
                    animation:cbdot 1.2s infinite ease-in-out; }
  .cb-typing span:nth-child(2) { animation-delay:.2s; } .cb-typing span:nth-child(3) { animation-delay:.4s; }
  @keyframes cbdot { 0%, 80%, 100% { opacity:.3; transform:translateY(0); } 40% { opacity:1; transform:translateY(-3px); } }
  .cb-divider { text-align:center; font-size:11px; color:var(--mute); margin:4px 0; }
  .cb-foot { border-top:1px solid var(--line); padding:8px 10px 9px; background:#fff; }
  .cb-ctx { font-size:12px; color:var(--mute); display:flex; align-items:center; gap:6px; margin:0 4px 7px; cursor:pointer; }
  .cb-inrow { display:flex; gap:8px; align-items:flex-end; }
  #cb-input { flex:1; resize:none; font:inherit; font-size:14px; padding:9px 13px; border:1px solid #cbd5e1; border-radius:20px;
              max-height:140px; outline:none; line-height:1.4; }
  #cb-input:focus { border-color:var(--accent); box-shadow:0 0 0 3px rgba(37,99,235,.15); }
  #cb-send { width:40px; height:40px; border-radius:50%; border:0; background:var(--accent); color:#fff; font-size:16px; cursor:pointer; flex:none; }
  #cb-send.stop { background:#ef4444; }
  .cb-links { display:flex; justify-content:space-between; gap:8px; font-size:11.5px; margin:6px 4px 0; color:var(--mute); }
  .cb-links button { border:0; background:none; color:var(--accent); cursor:pointer; font-size:11.5px; padding:0; }
  @media (max-width:560px) { #cb-panel, #cb-panel.big { right:0; bottom:0; width:100vw; height:100vh; border-radius:0; } }
</style>
</head>
<body>
<header>
  <h1>Car Dealer Sales - Why? Analysis with AI (database)</h1>
  <p id="sub"></p>
  <nav><a href="#findings">Findings</a><a href="#why">Why? diagnosis</a><a href="#ask">Ask AI</a><a href="#drill">Drill-down</a><a href="#discount">Discount explorer</a>
       <a href="#tests">Statistical tests</a><a href="#regression">Regression</a><a href="#notes">How to read this</a></nav>
</header>
<main>
  <section id="findings">
    <h2>Key diagnostic findings</h2>
    <ul class="findings" id="findings-list"></ul>
    <p class="note" style="margin-top:8px">Written automatically from the statistics below. They describe
      <b>associations in this spreadsheet</b>; none of them proves a cause.</p>
  </section>

  <section id="why">
    <h2>Why? Diagnose any make, model, salesperson or month</h2>
    <div class="card" id="why-card">
      <p class="note">Pick what to look at and what to measure, then pick the item to explain (or click a bar).
        The report splits its gap against the comparison into causes, tests whether the differences are real, and
        lists the likely reasons. Use <b>Ask AI about this</b> to have the AI analyst (Gemini) explain it in the chat.</p>
      <div class="controls">
        <label>Look at <select id="why-dim"></select></label>
        <label>Measure <select id="why-met"></select></label>
        <label>Explain <select id="why-item"></select></label>
        <label>Compare with <select id="why-cmp"></select></label>
        <button class="btn" id="why-top" type="button">Explain the best</button>
        <button class="btn" id="why-bottom" type="button">Explain the worst</button>
      </div>
      <div id="why-head" class="callout"></div>
      <div class="grid">
        <div>
          <h4>Ranking <span class="note" id="why-rank-note"></span></h4>
          <div id="why-rank" class="chart"></div>
        </div>
        <div>
          <h4>Month by month</h4>
          <div id="why-trend" class="chart"></div>
        </div>
      </div>
      <h4 style="margin-top:16px">Likely reasons (strongest evidence first)</h4>
      <ul class="reasons" id="why-reasons"></ul>
      <p class="note">These are associations found in the spreadsheet. The data has no stock levels, showroom traffic,
        marketing or customer details, so anything about demand or availability is a hypothesis to check.</p>
      <div class="grid" style="margin-top:8px">
        <div>
          <h4>What the gap is made of</h4>
          <p class="note" id="why-bridge-note"></p>
          <div id="why-bridge" class="chart"></div>
        </div>
        <div>
          <h4>Where the gap comes from</h4>
          <div class="controls"><label>Split by <select id="why-by"></select></label></div>
          <p class="note" id="why-split-note"></p>
          <div id="why-split" class="chart"></div>
        </div>
      </div>
      <h4 style="margin-top:16px">Side-by-side profile</h4>
      <p class="note">Per-sale averages and mix. p-values: Welch t-test for averages, Fisher exact test for shares,
        exact Poisson test for units. Small groups give wide uncertainty.</p>
      <div id="why-profile"></div>
      <div class="controls" style="margin-top:6px">
        <button class="btn primary" id="why-ask" type="button">Ask AI about this</button>
        <button class="btn" id="why-drill" type="button">Open these sales in the drill-down</button>
      </div>
    </div>
  </section>

  <section id="drill">
    <h2>Drill-down: where did the numbers come from?</h2>
    <div class="card" id="vb-card">
      <h4>Variance bridge: why was one month different from a normal month?</h4>
      <p class="note">Starts at the baseline, adds or subtracts each group's contribution, and ends at the selected month.
        Green bars pushed the month up, red bars pulled it down. <b>Click a step</b> to investigate it in the drill-down below.</p>
      <div class="controls">
        <label>Month <select id="vb-month"></select></label>
        <label>Metric <select id="vb-met"></select></label>
        <label>Explain by <select id="vb-dim"></select></label>
        <label>Compare with <select id="vb-base"></select></label>
      </div>
      <p class="note" id="vb-warn"></p>
      <div id="vb-chart" class="chart"></div>
      <div id="vb-summary" class="callout"></div>
    </div>

    <div class="card" id="dd-card">
      <h4>Click-through drill-down</h4>
      <p class="note">Click a bar to dig into that group. The path below shows where you are; click any step to go back.</p>
      <div class="crumbs" id="dd-crumbs"></div>
      <div class="controls">
        <label>Break down by <select id="dd-dim"></select></label>
        <label>Metric <select id="dd-met"></select></label>
        <button class="btn" id="dd-reset" type="button">Start again</button>
      </div>
      <div id="dd-kpis" class="kpis"></div>
      <div id="dd-chart" class="chart"></div>
      <h4 style="margin-top:14px">How does this slice compare with the rest of the sales?</h4>
      <p class="note">Per-sale averages for the slice vs all other sales, with a Welch t-test p-value. Small slices give
        unreliable p-values, and each extra comparison adds a chance of a false alarm.</p>
      <div id="dd-compare"></div>
      <h4 style="margin-top:14px">Individual sales in this slice</h4>
      <div id="dd-table"></div>
    </div>
  </section>

  <section id="discount">
    <h2>Discount vs margin explorer</h2>
    <div class="card">
      <h4>Scatter plot: does a bigger discount mean a thinner margin?</h4>
      <div class="controls">
        <label>Colour by <select id="dx-color"></select></label>
        <label>Only include <select id="dx-fdim"></select> <select id="dx-fval"></select></label>
        <label><input type="checkbox" id="dx-sep"> Separate trend line per group</label>
      </div>
      <p class="note" id="dx-stat"></p>
      <div id="dx-scatter" class="chart"></div>
      <div id="dx-groups"></div>
    </div>
    <div class="grid">
      <div class="card">
        <h4>Discount bands</h4>
        <div class="controls"><label>Number of bands <select id="dx-bands"></select></label></div>
        <div id="dx-band-chart" class="chart"></div>
        <div id="dx-band-table"></div>
      </div>
      <div class="card">
        <h4>What if discounts were capped?</h4>
        <p class="note">Slide to set the maximum discount (% of list price). Every sale discounted more than the cap is
          re-priced at the cap.</p>
        <div class="controls"><label>Cap <input type="range" id="dx-cap" min="0" max="10" step="0.25" value="4">
          <b id="dx-cap-out"></b></label></div>
        <div id="dx-cap-kpis" class="kpis"></div>
        <div id="dx-cap-text" class="callout warn"></div>
      </div>
    </div>
    <div class="card" style="margin-top:18px">
      <h4>Who discounts the most?</h4>
      <div class="controls"><label>Compare by <select id="dx-by"></select></label></div>
      <div id="dx-who-note" class="note"></div>
      <div id="dx-who"></div>
    </div>
  </section>

  <section id="tests">
    <h2>Statistical tests</h2>
    <p class="note">p-value = how surprising the result would be if there were really no effect. Below 0.05 is labelled
      "significant", but a significant result is not necessarily a big or important one: check the effect size too.</p>

    <h3>1. Is the data roughly normal? (decides which tests to trust)</h3>
    <div id="t-normal"></div>
    <h3>2. Correlations</h3>
    <div id="t-corr"></div>
    <h3 id="t-two-h"></h3>
    <div id="t-two"></div>
    <h3>4. Differences between several groups</h3>
    <div id="t-multi"></div>
    <div class="card">
      <h4>Group means with 95% confidence intervals</h4>
      <p class="note">If two intervals do not overlap, the groups very likely differ. Overlap does not prove they are the
        same, especially with small groups.</p>
      <div class="controls">
        <label>Variable <select id="gm-var"></select></label>
        <label>Group by <select id="gm-dim"></select></label>
      </div>
      <p class="note" id="gm-note"></p>
      <div id="gm-chart" class="chart"></div>
    </div>
    <h3>5. Are two categories linked? (chi-square)</h3>
    <p class="note">With only <span id="n-sales"></span> sales, many cells have expected counts below 5, which makes the
      classic chi-square p-value unreliable. The permutation p-value (shuffling the labels <span id="n-perm"></span> times)
      does not have that problem, so it is the one used for the verdict.</p>
    <div id="t-chi"></div>
    <h3>6. All tests together, with multiple-testing correction</h3>
    <p class="note">Running many tests raises the odds of a false positive. The Holm-adjusted p-value corrects for that;
      results that survive it are the most trustworthy.</p>
    <div id="t-holm"></div>
  </section>

  <section id="regression">
    <h2>Regression: what drives margin and profit?</h2>
    <p class="note">Each coefficient is the change in the outcome for a one-unit change in that predictor,
      <b>holding all the other predictors constant</b>. Category predictors compare with the most common category.
      This shows association, not proof of cause.</p>
    <div class="tabs" id="rg-tabs"></div>
    <div id="rg-body"></div>
  </section>

  <section id="notes">
    <h2>How to read this report</h2>
    <div class="card"><dl>
      <dt>Diagnostic vs descriptive</dt><dd>Descriptive analysis says what happened; diagnostic analysis looks for why, using drill-downs, comparisons, tests and models.</dd>
      <dt>Variance bridge</dt><dd>Splits a gap (month vs baseline) into each group's contribution. The pieces add up exactly to the gap. The volume / price split is: volume = (cars sold - usual cars) x usual price per car; price/mix = (price per car - usual price) x cars sold.</dd>
      <dt>Correlation (r)</dt><dd>-1 to +1: how closely two numbers move together. It does not show that one causes the other.</dd>
      <dt>p-value and significance</dt><dd>The chance of a result at least this extreme if nothing were going on. Below 0.05 is called significant. With few sales, real differences can still give large p-values.</dd>
      <dt>Confidence interval (CI)</dt><dd>A range that would contain the true value in 95% of repeated samples. A CI for a difference that includes 0 means no clear difference.</dd>
      <dt>Effect size</dt><dd>How big a difference is: Cohen's d (two groups), eta-squared (share of variance explained by groups), Cram&eacute;r's V (strength of association between categories), r (correlation).</dd>
      <dt>Welch t-test / Mann-Whitney</dt><dd>Compare two groups: means (without assuming equal spread) / ranks (no normality needed).</dd>
      <dt>ANOVA / Kruskal-Wallis</dt><dd>Compare several groups: means / ranks.</dd>
      <dt>Chi-square and permutation test</dt><dd>Test whether two categorical variables are linked; the permutation version shuffles the labels to get a p-value that stays valid with small counts.</dd>
      <dt>Holm correction</dt><dd>Adjusts p-values for running many tests at once.</dd>
      <dt>R&sup2; and adjusted R&sup2;</dt><dd>Share of the outcome's variation the model explains; the adjusted version penalises extra predictors.</dd>
      <dt>VIF</dt><dd>How much a predictor overlaps with the other predictors. Above about 5 means its coefficient is unstable.</dd>
      <dt>Standardised residual and Cook's distance</dt><dd>A standardised residual beyond +/-2 is an unusually badly predicted sale. Cook's distance above 4/n marks a sale that strongly pulls the fitted model.</dd>
      <dt>Breusch-Pagan test</dt><dd>Checks whether prediction errors are bigger for some sales than others. A small p-value means unequal spread, so standard errors may be off.</dd>
      <dt>Limits</dt><dd>Sixty sales is a small sample, and the data is fictional. Nothing here records the customer, negotiation, stock age or trade-ins, so unobserved factors can explain what the model cannot.</dd>
    </dl></div>
  </section>
</main>
<button id="cb-launch" type="button" aria-label="Open the AI analyst chat"><span class="cb-spark">✦</span> Ask the AI analyst <span class="cb-dot" id="cb-dot"></span></button>
<div id="cb-panel" role="dialog" aria-label="AI analyst chat">
  <div class="cb-head">
    <div class="cb-avatar">✦</div>
    <div class="cb-title"><b>Sales AI analyst</b><span id="cb-status">Checking connection…</span></div>
    <span style="flex:1"></span>
    <button id="cb-new" type="button" title="New conversation">⟲</button>
    <button id="cb-big" type="button" title="Bigger / smaller">⤢</button>
    <button id="cb-close" type="button" title="Close (Esc)">✕</button>
  </div>
  <div class="cb-msgs" id="cb-msgs" aria-live="polite"></div>
  <div class="cb-foot">
    <label class="cb-ctx"><input type="checkbox" id="cb-ctx"> <span id="cb-ctx-label">Include my Why? panel view</span></label>
    <div class="cb-inrow">
      <textarea id="cb-input" rows="1" placeholder="Ask why a car, model or salesperson sells more or less…"></textarea>
      <button id="cb-send" type="button" title="Send">➤</button>
    </div>
    <div class="cb-links"><span id="cb-note">Enter to send · Shift+Enter for a new line</span>
      <button id="cb-copy" type="button" title="Copies your question plus the full data briefing, to paste into gemini.google.com">Copy question + data</button></div>
  </div>
</div>
<div id="tip"></div>

<script>
"use strict";
const DATA = __RECORDS_JSON__;
const STATS = __STATS_JSON__;
const AI_INFO = __AI_JSON__;
const META = STATS.meta;
const PALETTE = ["#2563eb","#f97316","#10b981","#a855f7","#ef4444","#06b6d4","#eab308","#ec4899"];

/* ------------------------------------------------------------------ small helpers */
const $ = id => document.getElementById(id);
const val = id => $(id).value;
const chk = id => $(id).checked;
const esc = s => String(s).replace(/[&<>"']/g, c => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
const short = (s, n) => { s = String(s); n = n || 14; return s.length > n ? s.slice(0, n - 1) + "…" : s; };
const sum = a => a.reduce((x, y) => x + y, 0);
const mean = a => a.length ? sum(a) / a.length : NaN;
const minOf = a => a.reduce((x, y) => y < x ? y : x, Infinity);
const maxOf = a => a.reduce((x, y) => y > x ? y : x, -Infinity);
const variance = a => { if (a.length < 2) return NaN; const m = mean(a); return sum(a.map(x => (x - m) * (x - m))) / (a.length - 1); };
const fmtInt = v => Number.isFinite(v) ? Math.round(v).toLocaleString("en-US") : "-";
const fmt1 = v => Number.isFinite(v) ? String(+v.toFixed(1)) : "-";
const fmtN = (v, d) => Number.isFinite(v) ? v.toLocaleString("en-US", {minimumFractionDigits: d, maximumFractionDigits: d}) : "-";
const fmtSigned = (v, d) => Number.isFinite(v) ? (v >= 0 ? "+" : "-") + Math.abs(v).toLocaleString("en-US", {minimumFractionDigits: d, maximumFractionDigits: d}) : "-";
const fmtMoney = v => Number.isFinite(v) ? (v < 0 ? "-" : "") + "$" + Math.round(Math.abs(v)).toLocaleString("en-US") : "-";
const fmtSMoney = v => Number.isFinite(v) ? (v < 0 ? "-" : "+") + "$" + Math.round(Math.abs(v)).toLocaleString("en-US") : "-";
const fmtMoneyShort = v => {
  if (!Number.isFinite(v)) return "-";
  const a = Math.abs(v), s = v < 0 ? "-" : "";
  if (a >= 1e6) return s + "$" + (a / 1e6).toFixed(2) + "M";
  if (a >= 1e4) return s + "$" + Math.round(a / 1e3) + "K";
  if (a >= 1e3) return s + "$" + (a / 1e3).toFixed(1) + "K";
  return s + "$" + Math.round(a);
};
const fmtSMoneyShort = v => Number.isFinite(v) ? (v < 0 ? "-" : "+") + fmtMoneyShort(Math.abs(v)) : "-";
const fmtPct = v => Number.isFinite(v) ? (+v.toFixed(2)) + "%" : "-";
const fmtP = p => !Number.isFinite(p) ? "-" : p < 0.001 ? "< 0.001" : p.toFixed(3);
const pEq = p => !Number.isFinite(p) ? "p n/a" : p < 0.001 ? "p &lt; 0.001" : "p = " + p.toFixed(3);   // safe inside innerHTML
const VARS = {
  list:    {label:"List price ($)",       short:"List price",   money:true},
  disc:    {label:"Discount ($)",         short:"Discount",     money:true},
  sale:    {label:"Sale price ($)",       short:"Sale price",   money:true},
  profit:  {label:"Gross profit ($)",     short:"Gross profit", money:true},
  margin:  {label:"Margin (%)",           short:"Margin %",     money:false},
  discPct: {label:"Discount (% of list)", short:"Discount %",   money:false}
};
const VAR_KEYS = Object.keys(VARS);
const vfmt = k => VARS[k].money ? fmtMoneyShort : fmtPct;
const vfull = k => VARS[k].money ? fmtMoney : fmtPct;
const DIMS = {
  make:    {label:"Make",                   get:r => r.make},
  type:    {label:"Type (new / used)",      get:r => r.type},
  person:  {label:"Salesperson",            get:r => r.person},
  pay:     {label:"Payment method",         get:r => r.pay},
  vehicle: {label:"Vehicle (make + model)", get:r => r.vehicle},
  month:   {label:"Month",                  get:r => r.ml, order:r => r.ym}
};
const METRICS = {
  units:     {label:"Units sold",           f:rows => rows.length, fmt:fmt1, full:fmt1, sfmt:v => fmtSigned(v, 1).replace(".0", "")},
  sale:      {label:"Revenue",              f:rows => sum(rows.map(r => r.sale)),   fmt:fmtMoneyShort, full:fmtMoney, sfmt:fmtSMoneyShort, sfull:fmtSMoney},
  profit:    {label:"Gross profit",         f:rows => sum(rows.map(r => r.profit)), fmt:fmtMoneyShort, full:fmtMoney, sfmt:fmtSMoneyShort, sfull:fmtSMoney},
  avgSale:   {label:"Average sale price",   f:rows => mean(rows.map(r => r.sale)),   fmt:fmtMoneyShort, full:fmtMoney},
  avgProfit: {label:"Average gross profit", f:rows => mean(rows.map(r => r.profit)), fmt:fmtMoneyShort, full:fmtMoney},
  margin:    {label:"Margin (%)",           f:rows => { const s = sum(rows.map(r => r.sale)); return s ? sum(rows.map(r => r.profit)) / s * 100 : NaN; }, fmt:fmtPct, full:fmtPct}
};
METRICS.units.sfull = METRICS.units.sfmt;

function groupBy(rows, dim) {
  const d = DIMS[dim], m = new Map();
  rows.forEach(r => {
    const k = d.get(r);
    if (!m.has(k)) m.set(k, {key:k, label:k, rows:[], ord: d.order ? d.order(r) : 0});
    m.get(k).rows.push(r);
  });
  const arr = [...m.values()];
  arr.sort(d.order ? (a, b) => a.ord - b.ord : (a, b) => String(a.label).localeCompare(String(b.label)));
  return arr;
}
const ALL_MONTHS = (() => {
  const m = new Map(); DATA.forEach(r => m.set(r.ym, {ym:r.ym, ml:r.ml, mfull:r.mfull}));
  return [...m.values()].sort((a, b) => a.ym - b.ym).map(x => Object.assign(x, {partial: x.ym === META.partialYm}));
})();

/* ------------------------------------------------------------------ statistics used by the interactive parts */
function lgamma(x) {
  const c = [76.18009172947146, -86.50532032941677, 24.01409824083091, -1.231739572450155, 0.1208650973866179e-2, -0.5395239384953e-5];
  let y = x, tmp = x + 5.5; tmp -= (x + 0.5) * Math.log(tmp); let ser = 1.000000000190015;
  for (let j = 0; j < 6; j++) { y += 1; ser += c[j] / y; }
  return -tmp + Math.log(2.5066282746310005 * ser / x);
}
function betacf(a, b, x) {
  const FPMIN = 1e-300; let qab = a + b, qap = a + 1, qam = a - 1, c = 1, d = 1 - qab * x / qap;
  if (Math.abs(d) < FPMIN) d = FPMIN; d = 1 / d; let h = d;
  for (let m = 1; m <= 300; m++) {
    const m2 = 2 * m; let aa = m * (b - m) * x / ((qam + m2) * (a + m2));
    d = 1 + aa * d; if (Math.abs(d) < FPMIN) d = FPMIN; c = 1 + aa / c; if (Math.abs(c) < FPMIN) c = FPMIN; d = 1 / d; h *= d * c;
    aa = -(a + m) * (qab + m) * x / ((a + m2) * (qap + m2));
    d = 1 + aa * d; if (Math.abs(d) < FPMIN) d = FPMIN; c = 1 + aa / c; if (Math.abs(c) < FPMIN) c = FPMIN; d = 1 / d;
    const del = d * c; h *= del; if (Math.abs(del - 1) < 3e-12) break;
  }
  return h;
}
function ibeta(x, a, b) {                      // regularised incomplete beta function
  if (x <= 0) return 0; if (x >= 1) return 1;
  const bt = Math.exp(lgamma(a + b) - lgamma(a) - lgamma(b) + a * Math.log(x) + b * Math.log(1 - x));
  return x < (a + 1) / (a + b + 2) ? bt * betacf(a, b, x) / a : 1 - bt * betacf(b, a, 1 - x) / b;
}
const tTwoTailP = (t, df) => ibeta(df / (df + t * t), df / 2, 0.5);
function tCrit(df) {                           // two-sided 95% critical value of the t distribution
  let lo = 0, hi = 200;
  for (let i = 0; i < 80; i++) { const mid = (lo + hi) / 2; if (tTwoTailP(mid, df) > 0.05) lo = mid; else hi = mid; }
  return (lo + hi) / 2;
}
function quantile(sorted, p) {
  const n = sorted.length; if (!n) return NaN;
  const h = (n - 1) * p, lo = Math.floor(h), hi = Math.ceil(h);
  return sorted[lo] + (h - lo) * (sorted[hi] - sorted[lo]);
}
function linreg(xs, ys) {
  const n = xs.length; if (n < 3) return null;
  const mx = mean(xs), my = mean(ys); let sxy = 0, sxx = 0, syy = 0;
  for (let i = 0; i < n; i++) { const dx = xs[i] - mx, dy = ys[i] - my; sxy += dx * dy; sxx += dx * dx; syy += dy * dy; }
  if (!(sxx > 0)) return null;
  const slope = sxy / sxx, icpt = my - slope * mx, df = n - 2; let rss = 0;
  for (let i = 0; i < n; i++) { const e = ys[i] - icpt - slope * xs[i]; rss += e * e; }
  const se = Math.sqrt(rss / df / sxx), tc = tCrit(df);
  return {n, slope, icpt, se, r: syy > 0 ? sxy / Math.sqrt(sxx * syy) : NaN,
          p: se > 0 ? tTwoTailP(slope / se, df) : 0, lo: slope - tc * se, hi: slope + tc * se};
}
function welch(a, b) {
  const n1 = a.length, n2 = b.length; if (n1 < 2 || n2 < 2) return null;
  const v1 = variance(a), v2 = variance(b), se2 = v1 / n1 + v2 / n2; if (!(se2 > 0)) return null;
  const t = (mean(a) - mean(b)) / Math.sqrt(se2);
  const df = se2 * se2 / ((v1 / n1) * (v1 / n1) / (n1 - 1) + (v2 / n2) * (v2 / n2) / (n2 - 1));
  return {t, df, p: tTwoTailP(t, df)};
}
function anova(groups) {
  const g = groups.filter(a => a.length > 0), k = g.length, N = sum(g.map(a => a.length));
  if (k < 2 || N - k < 1) return null;
  const grand = mean([].concat(...g)); let ssb = 0, ssw = 0;
  g.forEach(a => { const m = mean(a); ssb += a.length * (m - grand) * (m - grand); a.forEach(x => ssw += (x - m) * (x - m)); });
  const df1 = k - 1, df2 = N - k; if (!(ssw > 0)) return null;
  const F = (ssb / df1) / (ssw / df2);
  return {F, df1, df2, p: ibeta(df2 / (df2 + df1 * F), df2 / 2, df1 / 2), eta2: ssb / (ssb + ssw)};
}

/* ------------------------------------------------------------------ tooltip + svg helpers */
const tip = $("tip");
function moveTip(ev) {
  const pad = 14; let x = ev.clientX + pad, y = ev.clientY + pad;
  const w = tip.offsetWidth, h = tip.offsetHeight;
  if (x + w > innerWidth - 8) x = ev.clientX - w - pad;
  if (y + h > innerHeight - 8) y = ev.clientY - h - pad;
  tip.style.left = Math.max(4, x) + "px"; tip.style.top = Math.max(4, y) + "px";
}
function hover(node, htmlFn) {
  node.addEventListener("mouseenter", e => { tip.innerHTML = htmlFn(); tip.style.display = "block"; moveTip(e); });
  node.addEventListener("mousemove", moveTip);
  node.addEventListener("mouseleave", () => { tip.style.display = "none"; });
}
const NS = "http://www.w3.org/2000/svg";
function S(tag, attrs, parent) {
  const e = document.createElementNS(NS, tag);
  for (const k in attrs) if (attrs[k] != null) e.setAttribute(k, attrs[k]);
  if (parent) parent.appendChild(e);
  return e;
}
function T(parent, x, y, text, attrs) {
  const t = S("text", Object.assign({x:x, y:y}, attrs || {}), parent);
  t.textContent = text;
  return t;
}
function canvas(id, height) {
  tip.style.display = "none";          // a redraw removes the hovered shape, so hide any stuck tooltip
  const box = $(id); box.innerHTML = "";
  const W = Math.max(320, box.clientWidth || 600), H = height || 360;
  const svg = S("svg", {width:W, height:H, viewBox:"0 0 " + W + " " + H}, box);
  return {box:box, svg:svg, W:W, H:H};
}
function emptyMsg(c, text) { T(c.svg, c.W / 2, c.H / 2, text || "No data for this selection", {"text-anchor":"middle", fill:"#6b7280"}); }
const lin = (d0, d1, r0, r1) => v => d1 === d0 ? (r0 + r1) / 2 : r0 + (v - d0) / (d1 - d0) * (r1 - r0);
function niceTicks(min, max, count) {
  count = count || 5;
  if (min === max) { if (min === 0) max = 1; else { const d = Math.abs(min) * 0.1; min -= d; max += d; } }
  const raw = (max - min) / count, mag = Math.pow(10, Math.floor(Math.log10(raw))), norm = raw / mag;
  const step = (norm < 1.5 ? 1 : norm < 3 ? 2 : norm < 7 ? 5 : 10) * mag;
  const lo = Math.floor(min / step + 1e-9) * step, hi = Math.ceil(max / step - 1e-9) * step, ticks = [];
  for (let i = 0; ; i++) { const v = lo + i * step; if (v > hi + step * 1e-9) break; ticks.push(+v.toFixed(10)); }
  return {ticks:ticks, lo:lo, hi:hi};
}
const GRID = "#e5e7eb", AXIS = "#9ca3af", TXT = "#6b7280";
function yAxis(c, m, sc, ticks, fmt, label) {
  ticks.forEach(t => {
    const y = sc(t);
    S("line", {x1:m.l, x2:c.W - m.r, y1:y, y2:y, stroke:GRID}, c.svg);
    T(c.svg, m.l - 8, y + 4, fmt(t), {"text-anchor":"end", "font-size":11, fill:TXT});
  });
  if (label) { const cy = (m.t + c.H - m.b) / 2;
    T(c.svg, 13, cy, label, {transform:"rotate(-90 13 " + cy + ")", "text-anchor":"middle", "font-size":11, fill:TXT}); }
}
function xAxisLine(c, m) { S("line", {x1:m.l, x2:c.W - m.r, y1:c.H - m.b, y2:c.H - m.b, stroke:AXIS}, c.svg); }
function xLabel(c, x, y, text, rot, maxLen) {
  T(c.svg, x, y, short(text, maxLen || 16), {"text-anchor": rot ? "end" : "middle", "font-size":11, fill:"#374151",
    transform: rot ? "rotate(-35 " + x + " " + y + ")" : null});
}
function legend(c, items, x, y) {
  let cx = x;
  items.forEach(it => {
    S("rect", {x:cx, y:y - 9, width:11, height:11, fill:it.color, rx:2}, c.svg);
    T(c.svg, cx + 16, y, short(it.label, 18), {"font-size":11.5, fill:"#374151"});
    cx += 16 + Math.max(24, short(it.label, 18).length * 6.6) + 12;
  });
}
function drawBars(id, items, M, opts) {
  opts = opts || {};
  const c = canvas(id, opts.height || 340);
  items = items.filter(i => Number.isFinite(i.value));
  if (!items.length) return emptyMsg(c);
  const vals = items.map(i => i.value), nt = niceTicks(Math.min(0, minOf(vals)), Math.max(0, maxOf(vals)));
  const rot = items.length > 7, m = {l:64, r:16, t:26, b: rot ? 74 : 44};
  const y = lin(nt.lo, nt.hi, c.H - m.b, m.t);
  yAxis(c, m, y, nt.ticks, M.fmt, M.label);
  const bw = (c.W - m.l - m.r) / items.length, barW = Math.min(bw * 0.7, 72), xc = i => m.l + bw * (i + 0.5);
  items.forEach((it, i) => {
    const y0 = y(0), y1 = y(it.value);
    const r = S("rect", {x:xc(i) - barW / 2, y:Math.min(y0, y1), width:barW, height:Math.max(1, Math.abs(y0 - y1)), fill:opts.color || PALETTE[0], rx:2}, c.svg);
    hover(r, () => "<b>" + esc(it.label) + "</b><br>" + M.label + ": " + M.full(it.value) + (it.extra ? "<br>" + it.extra : ""));
    if (opts.onClick) { r.style.cursor = "pointer"; r.addEventListener("click", () => opts.onClick(it)); }
    if (items.length <= 16) T(c.svg, xc(i), Math.min(y0, y1) - 5, M.fmt(it.value), {"text-anchor":"middle", "font-size":11, fill:"#374151"});
    xLabel(c, xc(i), c.H - m.b + 16, it.label, rot);
  });
  xAxisLine(c, m);
}
function tbl(headers, rows, keyFirst) {
  const cell = c => (c && typeof c === "object" && "html" in c) ? c.html : esc(c);
  return '<div class="table-wrap"><table><thead><tr>' + headers.map(h => "<th>" + esc(h) + "</th>").join("") + "</tr></thead><tbody>" +
    rows.map(r => "<tr" + (keyFirst && keyFirst.has(r[0]) ? ' class="key"' : "") + ">" + r.map(c => "<td>" + cell(c) + "</td>").join("") + "</tr>").join("") +
    "</tbody></table></div>";
}
const badge = (p, a) => ({html: p < (a || META.alpha) ? '<span class="badge sig">significant</span>' : '<span class="badge ns">not significant</span>'});
const boldP = (p, a) => ({html: p < (a || META.alpha) ? "<b>" + esc(fmtP(p)) + "</b>" : esc(fmtP(p))});
const emptyNote = t => '<p class="note">' + esc(t) + "</p>";

/* ------------------------------------------------------------------ 1. findings */
function renderFindings() {
  $("sub").textContent = META.n + " sales, " + META.minDate + " to " + META.maxDate + ". Click, hover and use the controls: the charts and tables below respond.";
  $("findings-list").innerHTML = STATS.findings.map(f => "<li>" + f + "</li>").join("");
  $("n-sales").textContent = META.n; $("n-perm").textContent = META.nPerm.toLocaleString("en-US");
}

/* ------------------------------------------------------------------ 2a. variance bridge */
function bridgeCompute() {
  const mo = +val("vb-month"), met = val("vb-met"), dim = val("vb-dim"), base = val("vb-base"), M = METRICS[met], get = DIMS[dim].get;
  const idx = ALL_MONTHS.findIndex(m => m.ym === mo), cur = ALL_MONTHS[idx];
  let bm, baseLabel;
  if (base === "prev") { bm = idx > 0 ? [ALL_MONTHS[idx - 1]] : []; baseLabel = "the previous month"; }
  else if (base === "avgFull") { bm = ALL_MONTHS.filter(m => m.ym !== mo && !m.partial); baseLabel = "the average of the other full months"; }
  else { bm = ALL_MONTHS.filter(m => m.ym !== mo); baseLabel = "the average of all other months"; }
  if (!bm.length) return {error: "There is no baseline month to compare with."};
  const byMonth = new Map(); ALL_MONTHS.forEach(m => byMonth.set(m.ym, [])); DATA.forEach(r => byMonth.get(r.ym).push(r));
  const valueIn = (ym, cat) => M.f(byMonth.get(ym).filter(r => get(r) === cat));
  const cats = [...new Set(DATA.map(get))];
  const items = cats.map(cat => { const v = valueIn(mo, cat), b = mean(bm.map(m => valueIn(m.ym, cat))); return {key:cat, label:cat, v:v, b:b, d:v - b}; })
    .filter(i => i.v !== 0 || i.b !== 0).sort((a, b) => b.d - a.d);
  const totalM = M.f(byMonth.get(mo)), totalB = mean(bm.map(m => M.f(byMonth.get(m.ym))));
  const unitsM = byMonth.get(mo).length, unitsB = mean(bm.map(m => byMonth.get(m.ym).length));
  let vol = null, price = null;
  if (met !== "units" && unitsB > 0 && unitsM > 0) {
    const perM = totalM / unitsM, perB = totalB / unitsB;
    vol = (unitsM - unitsB) * perB; price = (perM - perB) * unitsM;
    return {M, cur, items, totalM, totalB, gap:totalM - totalB, unitsM, unitsB, perM, perB, vol, price, baseLabel, dim, base};
  }
  return {M, cur, items, totalM, totalB, gap:totalM - totalB, unitsM, unitsB, vol, price, baseLabel, dim, base};
}
function drawBridge() {
  const r = bridgeCompute(), c = canvas("vb-chart", 390);
  const cur = ALL_MONTHS.find(m => m.ym === +val("vb-month"));
  $("vb-warn").textContent = (cur && cur.partial)
    ? "Note: the data ends on " + META.maxDate + ", so " + cur.mfull + " covers only part of the month and will look low."
    : (val("vb-base") === "avgAll" && META.partialYm ? "Note: the baseline includes the partial month at the end of the data, which pulls the average down." : "");
  if (r.error) { emptyMsg(c, r.error); $("vb-summary").textContent = ""; return; }
  const M = r.M, steps = [{label:"Baseline", kind:"total", from:0, to:r.totalB}];
  let cum = r.totalB;
  r.items.forEach(it => { steps.push({label:it.label, kind: it.d >= 0 ? "up" : "down", from:cum, to:cum + it.d, it:it}); cum += it.d; });
  steps.push({label:r.cur.mfull, kind:"final", from:0, to:r.totalM});
  const all = [0]; steps.forEach(s => { all.push(s.from, s.to); });
  const nt = niceTicks(minOf(all), maxOf(all)), rot = steps.length > 7, m = {l:64, r:16, t:30, b: rot ? 78 : 48};
  const y = lin(nt.lo, nt.hi, c.H - m.b, m.t);
  yAxis(c, m, y, nt.ticks, M.fmt, M.label);
  const bw = (c.W - m.l - m.r) / steps.length, barW = Math.min(bw * 0.7, 70), xc = i => m.l + bw * (i + 0.5);
  const COL = {total:"#64748b", up:"#10b981", down:"#ef4444", final:"#2563eb"};
  steps.forEach((s, i) => {
    const y0 = y(s.from), y1 = y(s.to);
    if (i < steps.length - 1) S("line", {x1:xc(i) + barW / 2, x2:xc(i + 1) - barW / 2, y1:y(s.to), y2:y(s.to), stroke:"#9ca3af", "stroke-dasharray":"3 3"}, c.svg);
    const rect = S("rect", {x:xc(i) - barW / 2, y:Math.min(y0, y1), width:barW, height:Math.max(2, Math.abs(y0 - y1)), fill:COL[s.kind], rx:2}, c.svg);
    if (s.it) {
      hover(rect, () => "<b>" + esc(s.label) + "</b><br>In " + esc(r.cur.mfull) + ": " + M.full(s.it.v) + "<br>Baseline: " + M.full(s.it.b) +
        "<br>Change: <b>" + M.sfull(s.it.d) + "</b>" + (r.gap ? " (" + (s.it.d / r.gap * 100).toFixed(0) + "% of the gap)" : "") + "<br><i>Click to drill down</i>");
      rect.style.cursor = "pointer"; rect.addEventListener("click", () => bridgeToDrill(s.it.key));
    } else {
      hover(rect, () => "<b>" + esc(s.label) + "</b><br>" + M.label + ": " + M.full(s.kind === "total" ? r.totalB : r.totalM));
    }
    const lab = s.it ? M.sfmt(s.it.d) : M.fmt(s.kind === "total" ? r.totalB : r.totalM);
    T(c.svg, xc(i), Math.min(y0, y1) - 5, lab, {"text-anchor":"middle", "font-size":11, fill:"#374151"});
    xLabel(c, xc(i), c.H - m.b + 16, s.label, rot);
  });
  xAxisLine(c, m);
  const pct = r.totalB ? " (" + fmtSigned(r.gap / r.totalB * 100, 0) + "%)" : "";
  let h = "<b>" + esc(r.cur.mfull) + "</b>: " + M.label.toLowerCase() + " was " + M.full(r.totalM) + " against a baseline of " + M.full(r.totalB) +
    " (" + r.baseLabel + "), a gap of <b>" + M.sfull(r.gap) + "</b>" + pct + ".";
  if (r.vol !== null && Math.abs(r.gap) > 1e-9) {
    h += "<br><b>Volume vs price:</b> selling " + fmt1(r.unitsM) + " cars instead of about " + fmt1(r.unitsB) + " explains " + fmtSMoney(r.vol) +
      " (" + (r.vol / r.gap * 100).toFixed(0) + "% of the gap); the average " + (M === METRICS.sale ? "sale price" : "gross profit per car") + " of " + fmtMoney(r.perM) +
      " vs " + fmtMoney(r.perB) + " explains " + fmtSMoney(r.price) + " (" + (r.price / r.gap * 100).toFixed(0) + "%).";
  }
  const pos = r.items.filter(i => i.d > 0).slice(0, 2), neg = r.items.filter(i => i.d < 0).slice(-1);
  if (pos.length) h += "<br><b>Biggest push up:</b> " + pos.map(i => esc(i.label) + " (" + M.sfull(i.d) + ")").join(", ") + ".";
  if (neg.length) h += " <b>Biggest drag:</b> " + neg.map(i => esc(i.label) + " (" + M.sfull(i.d) + ")").join(", ") + ".";
  $("vb-summary").innerHTML = h;
}
function bridgeToDrill(key) {
  const mo = ALL_MONTHS.find(m => m.ym === +val("vb-month"));
  dd.path = [{dim:"month", key:mo.ml}, {dim:val("vb-dim"), key:key}];
  ddNextDim(); renderDrill();
  $("dd-card").scrollIntoView({behavior:"smooth", block:"start"});
}

/* ------------------------------------------------------------------ 2b. click-through drill-down */
const DD_ORDER = ["month", "make", "person", "type", "pay", "vehicle"];
const dd = {path:[], dim:"month", sort:{key:"date", dir:1}};
const ddUnused = () => { const used = new Set(dd.path.map(p => p.dim)); return DD_ORDER.filter(d => !used.has(d)); };
function ddNextDim() { const un = ddUnused(); dd.dim = un.length ? un[0] : null; }
const ddRows = () => DATA.filter(r => dd.path.every(p => DIMS[p.dim].get(r) === p.key));
function renderDrill() {
  const rows = ddRows(), un = ddUnused(), M = METRICS[val("dd-met")];
  if (dd.dim && !un.includes(dd.dim)) ddNextDim();
  const sel = $("dd-dim");
  sel.innerHTML = un.map(d => '<option value="' + d + '">' + esc(DIMS[d].label) + "</option>").join("");
  sel.disabled = !un.length; if (dd.dim) sel.value = dd.dim;
  // breadcrumbs
  const crumbs = $("dd-crumbs"); crumbs.innerHTML = "";
  const mk = (text, last, fn) => { const b = document.createElement("button"); b.type = "button"; b.className = "crumb" + (last ? " last" : ""); b.textContent = text; b.addEventListener("click", fn); crumbs.appendChild(b); };
  mk("All sales", !dd.path.length, () => { if (dd.path.length) dd.dim = dd.path[0].dim; dd.path = []; renderDrill(); });
  dd.path.forEach((p, i) => {
    crumbs.appendChild(document.createTextNode(" › "));
    mk(DIMS[p.dim].label + ": " + p.key, i === dd.path.length - 1, () => { dd.dim = dd.path[i + 1] ? dd.path[i + 1].dim : dd.dim; dd.path = dd.path.slice(0, i + 1); ddNextDim(); renderDrill(); });
  });
  // KPIs
  const tot = {n:DATA.length, s:sum(DATA.map(r => r.sale)), p:sum(DATA.map(r => r.profit))};
  const sl = {n:rows.length, s:sum(rows.map(r => r.sale)), p:sum(rows.map(r => r.profit))};
  const share = (a, b) => b ? (a / b * 100).toFixed(1) + "% of all" : "";
  $("dd-kpis").innerHTML = [["Sales", fmtInt(sl.n), share(sl.n, tot.n)], ["Revenue", fmtMoney(sl.s), share(sl.s, tot.s)],
    ["Gross profit", fmtMoney(sl.p), share(sl.p, tot.p)], ["Margin", sl.s ? (sl.p / sl.s * 100).toFixed(1) + "%" : "-", "all sales: " + (tot.p / tot.s * 100).toFixed(1) + "%"]]
    .map(k => '<div class="kpi"><span>' + k[0] + "</span><b>" + k[1] + "</b><small>" + k[2] + "</small></div>").join("");
  // chart
  if (!dd.dim) { const c = canvas("dd-chart", 120); emptyMsg(c, "Nothing left to break down. See the individual sales below."); }
  else {
    let items = groupBy(rows, dd.dim).map(g => ({key:g.key, label:g.label, value:M.f(g.rows), extra:g.rows.length + " sale" + (g.rows.length === 1 ? "" : "s") + "<br><i>Click to drill down</i>"}));
    if (dd.dim !== "month") items.sort((a, b) => (b.value || 0) - (a.value || 0));
    drawBars("dd-chart", items, M, {onClick: it => { dd.path.push({dim:dd.dim, key:it.key}); ddNextDim(); renderDrill(); }});
  }
  // comparison table
  const restRows = DATA.filter(r => !rows.includes(r));
  if (!dd.path.length) $("dd-compare").innerHTML = emptyNote("Pick a group above to compare it with the rest of the sales.");
  else if (rows.length < 2 || restRows.length < 2) $("dd-compare").innerHTML = emptyNote("Too few sales in this slice or in the rest to compare.");
  else {
    const specs = [["Average sale price", "sale", fmtMoney], ["Average list price", "list", fmtMoney], ["Average discount (% of list)", "discPct", v => fmtN(v, 2) + "%"],
                   ["Average gross profit", "profit", fmtMoney], ["Average margin per sale", "margin", v => fmtN(v, 2) + "%"]];
    $("dd-compare").innerHTML = tbl(["Measure", "This slice", "Rest of sales", "Difference", "p-value", ""], specs.map(sp => {
      const a = rows.map(r => r[sp[1]]), b = restRows.map(r => r[sp[1]]), w = welch(a, b), ma = mean(a), mb = mean(b);
      const diff = sp[1] === "sale" || sp[1] === "list" || sp[1] === "profit" ? fmtSMoney(ma - mb) : fmtSigned(ma - mb, 2) + (sp[1] === "margin" || sp[1] === "discPct" ? " pts" : "");
      return [sp[0], sp[2](ma), sp[2](mb), diff, w ? boldP(w.p) : "-", w ? badge(w.p) : ""];
    }));
  }
  // sales table
  const cols = [["id","Sale ID"],["date","Date"],["person","Salesperson"],["vehicle","Vehicle"],["type","Type"],["list","List price"],["discPct","Discount %"],["sale","Sale price"],["profit","Gross profit"],["margin","Margin %"],["pay","Payment"]];
  const k = dd.sort.key, dir = dd.sort.dir, sorted = [...rows].sort((a, b) => (a[k] < b[k] ? -1 : a[k] > b[k] ? 1 : 0) * dir), shown = sorted.slice(0, 60);
  const money = new Set(["list", "sale", "profit"]);
  $("dd-table").innerHTML = '<div class="table-wrap" style="max-height:380px;overflow:auto"><table><thead><tr>' +
    cols.map(cl => '<th class="sortable" data-k="' + cl[0] + '">' + cl[1] + (cl[0] === k ? (dir > 0 ? " ▲" : " ▼") : "") + "</th>").join("") + "</tr></thead><tbody>" +
    shown.map(r => "<tr>" + cols.map(cl => { const v = r[cl[0]]; return "<td>" + esc(money.has(cl[0]) ? fmtMoney(v) : (cl[0] === "discPct" || cl[0] === "margin") ? v.toFixed(1) + "%" : v) + "</td>"; }).join("") + "</tr>").join("") +
    "</tbody></table></div>" + (rows.length > shown.length ? emptyNote("Showing the first " + shown.length + " of " + rows.length + " sales. Click a heading to sort.") : emptyNote("Click a heading to sort."));
  document.querySelectorAll("#dd-table th.sortable").forEach(th => th.addEventListener("click", () => {
    const key = th.dataset.k; dd.sort = {key:key, dir: dd.sort.key === key ? -dd.sort.dir : 1}; renderDrill();
  }));
}

/* ------------------------------------------------------------------ 3. discount vs margin explorer */
const DX_COLOR_DIMS = ["type", "make", "person", "pay"];
const dxRows = () => { const fd = val("dx-fdim"), fv = val("dx-fval"); return fd === "none" ? DATA : DATA.filter(r => DIMS[fd].get(r) === fv); };
function dxFillValues() {
  const fd = val("dx-fdim"), sel = $("dx-fval");
  sel.style.display = fd === "none" ? "none" : "";
  if (fd === "none") { sel.innerHTML = ""; sel.disabled = true; return; }
  sel.disabled = false;
  sel.innerHTML = [...new Set(DATA.map(DIMS[fd].get))].sort().map(v => '<option value="' + esc(v) + '">' + esc(v) + "</option>").join("");
}
function drawDxScatter(rows) {
  const color = val("dx-color"), sep = chk("dx-sep") && color !== "none", c = canvas("dx-scatter", 410);
  if (rows.length < 3) { emptyMsg(c, "Not enough sales for this selection"); $("dx-stat").textContent = ""; $("dx-groups").innerHTML = ""; return; }
  const m = {l:64, r:16, t:40, b:48}, xs = rows.map(r => r.discPct), ys = rows.map(r => r.margin);
  const pad = (a, b) => { const p = (b - a) * 0.06 || 1; return [a - p, b + p]; };
  const px = pad(minOf(xs), maxOf(xs)), py = pad(minOf(ys), maxOf(ys));
  if (minOf(xs) >= 0 && px[0] < 0) px[0] = 0;                 // a discount cannot be negative
  const xt = niceTicks(px[0], px[1], 6), yt = niceTicks(py[0], py[1], 6);
  const x = lin(xt.lo, xt.hi, m.l, c.W - m.r), y = lin(yt.lo, yt.hi, c.H - m.b, m.t);
  yAxis(c, m, y, yt.ticks, v => fmtN(v, 0) + "%", "Margin (% of sale price)");
  xt.ticks.forEach(t => { S("line", {x1:x(t), x2:x(t), y1:m.t, y2:c.H - m.b, stroke:GRID}, c.svg);
    T(c.svg, x(t), c.H - m.b + 16, fmtN(t, 1) + "%", {"text-anchor":"middle", "font-size":11, fill:TXT}); });
  T(c.svg, (m.l + c.W - m.r) / 2, c.H - 6, "Discount (% of list price)", {"text-anchor":"middle", "font-size":11, fill:TXT});
  xAxisLine(c, m);
  const groups = color === "none" ? [{label:"All sales", rows:rows}] : groupBy(rows, color), colorIdx = new Map(groups.map((g, i) => [g.label, i]));
  const line = (reg, xr, col) => { if (!reg) return; const a = minOf(xr), b = maxOf(xr);
    S("line", {x1:x(a), y1:y(reg.icpt + reg.slope * a), x2:x(b), y2:y(reg.icpt + reg.slope * b), stroke:col, "stroke-width":2, "stroke-dasharray":"7 4"}, c.svg); };
  if (sep) groups.forEach((g, i) => line(linreg(g.rows.map(r => r.discPct), g.rows.map(r => r.margin)), g.rows.map(r => r.discPct), PALETTE[i % PALETTE.length]));
  else line(linreg(xs, ys), xs, "#111827");
  rows.forEach(r => {
    const gi = color === "none" ? 0 : colorIdx.get(DIMS[color].get(r));
    const dot = S("circle", {cx:x(r.discPct), cy:y(r.margin), r:5.5, fill:PALETTE[gi % PALETTE.length], "fill-opacity":0.8, stroke:"#fff", "stroke-width":1}, c.svg);
    hover(dot, () => "<b>" + esc(r.id) + " - " + esc(r.vehicle) + "</b><br>" + esc(r.person) + " (" + esc(r.type) + ", " + esc(r.pay) + ")<br>List " + fmtMoney(r.list) +
      ", discount " + fmtN(r.discPct, 2) + "%<br>Sale " + fmtMoney(r.sale) + ", profit " + fmtMoney(r.profit) + "<br>Margin " + fmtN(r.margin, 2) + "%");
  });
  if (color !== "none") legend(c, groups.map((g, i) => ({label:g.label, color:PALETTE[i % PALETTE.length]})), m.l, 16);
  const all = linreg(xs, ys);
  if (all) {
    $("dx-stat").innerHTML = "<b>All plotted sales (n = " + all.n + "):</b> r = " + fmtN(all.r, 2) + ", p " + (all.p < 0.001 ? "< 0.001" : "= " + all.p.toFixed(3)) +
      ". Each +1 percentage point of discount goes with <b>" + fmtSigned(all.slope, 2) + "</b> points of margin (95% CI " + fmtSigned(all.lo, 2) + " to " + fmtSigned(all.hi, 2) + ")." +
      (all.n < 15 ? " <b>Very few sales: treat this as a rough guide only.</b>" : "");
  } else $("dx-stat").textContent = "";
  $("dx-groups").innerHTML = tbl([color === "none" ? "Group" : DIMS[color].label, "Sales", "Avg discount %", "Avg margin %", "r", "Slope (pts per +1 pt)", "p-value"],
    groups.map(g => { const reg = linreg(g.rows.map(r => r.discPct), g.rows.map(r => r.margin));
      return [g.label, g.rows.length, fmtN(mean(g.rows.map(r => r.discPct)), 2) + "%", fmtN(mean(g.rows.map(r => r.margin)), 2) + "%",
              reg ? fmtN(reg.r, 2) : "-", reg ? fmtSigned(reg.slope, 2) : "-", reg ? boldP(reg.p) : "-"]; })) +
    emptyNote("Compare the slopes: if every group slopes down, discounting hurts margin everywhere; if a group is flat, discounts are not the main driver there.");
}
function renderDxBands(rows) {
  const k = +val("dx-bands");
  if (rows.length < k) { const c = canvas("dx-band-chart", 120); emptyMsg(c, "Not enough sales for this many bands"); $("dx-band-table").innerHTML = ""; return; }
  const xs = rows.map(r => r.discPct), lo = minOf(xs), hi = maxOf(xs), w = (hi - lo) / k || 1;
  const bands = Array.from({length:k}, (_, i) => ({lo:lo + i * w, hi:lo + (i + 1) * w, rows:[]}));
  rows.forEach(r => bands[Math.min(k - 1, Math.floor((r.discPct - lo) / w))].rows.push(r));
  const label = b => fmtN(b.lo, 1) + "-" + fmtN(b.hi, 1) + "%";
  drawBars("dx-band-chart", bands.map(b => ({key:label(b), label:label(b), value: b.rows.length ? mean(b.rows.map(r => r.margin)) : NaN, extra:b.rows.length + " sales"})),
    {label:"Average margin per sale", fmt:fmtPct, full:fmtPct}, {color:PALETTE[2], height:300});
  $("dx-band-table").innerHTML = tbl(["Discount band", "Sales", "Avg margin", "Avg profit per sale", "Total profit"],
    bands.map(b => [label(b), b.rows.length, b.rows.length ? fmtN(mean(b.rows.map(r => r.margin)), 2) + "%" : "-", b.rows.length ? fmtMoney(mean(b.rows.map(r => r.profit))) : "-", fmtMoney(sum(b.rows.map(r => r.profit)))]));
}
function renderDxCap(rows) {
  const cap = +val("dx-cap"); $("dx-cap-out").textContent = fmtN(cap, 2) + "%";
  if (!rows.length) { $("dx-cap-kpis").innerHTML = ""; $("dx-cap-text").textContent = "No sales selected."; return; }
  const over = rows.filter(r => r.discPct > cap), recovered = sum(over.map(r => r.disc - cap / 100 * r.list)), profitOfOver = sum(over.map(r => r.profit));
  const profit = sum(rows.map(r => r.profit)), rev = sum(rows.map(r => r.sale)), newProfit = profit + recovered, newRev = rev + recovered;
  const breakEven = recovered > 0 ? recovered / (recovered + profitOfOver) : NaN;
  $("dx-cap-kpis").innerHTML = [["Sales above the cap", over.length + " of " + rows.length, over.length ? fmtN(over.length / rows.length * 100, 0) + "% of sales" : ""],
    ["Extra profit if all still sold", fmtMoney(recovered), fmtN(profit ? recovered / profit * 100 : 0, 1) + "% more than now"],
    ["Margin now", fmtN(rev ? profit / rev * 100 : NaN, 2) + "%", fmtMoney(profit) + " profit"],
    ["Margin with cap", fmtN(newRev ? newProfit / newRev * 100 : NaN, 2) + "%", fmtMoney(newProfit) + " profit"]]
    .map(k => '<div class="kpi"><span>' + k[0] + "</span><b>" + k[1] + "</b><small>" + k[2] + "</small></div>").join("");
  $("dx-cap-text").innerHTML = over.length
    ? "<b>This is a best case, not a forecast.</b> It assumes every buyer would still have paid the higher price. Lose just <b>" + fmtN(breakEven * 100, 0) +
      "%</b> of those " + over.length + " deals (about " + (breakEven * over.length).toFixed(1) + " of them) and the cap would cost more profit than it recovers. Customer behaviour is not in this data."
    : "No sale in this selection was discounted more than " + fmtN(cap, 2) + "%, so a cap at this level changes nothing.";
}
function renderDxWho(rows) {
  const dim = val("dx-by"), gs = groupBy(rows, dim);
  if (!gs.length) { $("dx-who").innerHTML = ""; $("dx-who-note").textContent = ""; return; }
  const a1 = anova(gs.map(g => g.rows.map(r => r.discPct))), a2 = anova(gs.map(g => g.rows.map(r => r.margin)));
  $("dx-who-note").innerHTML = "One-way ANOVA across these groups: discount % " + (a1 ? pEq(a1.p) : "n/a") + ", margin % " + (a2 ? pEq(a2.p) : "n/a") +
    ". Groups with few sales are noisy." + (a1 && a1.p >= META.alpha ? " Differences in discount behaviour are not statistically significant here." : "");
  gs.sort((a, b) => mean(b.rows.map(r => r.discPct)) - mean(a.rows.map(r => r.discPct)));
  $("dx-who").innerHTML = tbl([DIMS[dim].label, "Sales", "Avg discount %", "Avg margin %", "Avg profit per sale"],
    gs.map(g => [g.label, g.rows.length, fmtN(mean(g.rows.map(r => r.discPct)), 2) + "%", fmtN(mean(g.rows.map(r => r.margin)), 2) + "%", fmtMoney(mean(g.rows.map(r => r.profit)))]));
}
function renderDx() { const rows = dxRows(); drawDxScatter(rows); renderDxBands(rows); renderDxCap(rows); renderDxWho(rows); }

/* ------------------------------------------------------------------ 4. statistical tests */
function renderTests() {
  const A = META.alpha, tg = STATS.twogroup;
  $("t-normal").innerHTML = tbl(["Variable", "n", "Shapiro-Wilk W", "p-value", "Verdict"], STATS.normality.map(r =>
    [r.label, r.n, fmtN(r.W, 3), fmtP(r.p), {html: r.p >= A ? '<span class="badge ns">roughly normal</span>' : '<span class="badge warn">not normal</span>'}])) +
    emptyNote("\"Not normal\" means the rank-based tests (Mann-Whitney, Kruskal-Wallis, Spearman) are safer than the mean-based ones.");
  $("t-corr").innerHTML = tbl(["Pair", "Pearson r", "95% CI", "p-value", "Strength", "Spearman rho", "p-value", "Verdict"], STATS.corr.map(r =>
    [r.label, fmtN(r.r, 2), fmtN(r.lo, 2) + " to " + fmtN(r.hi, 2), boldP(r.p), r.size, fmtN(r.rho, 2), fmtP(r.prho), badge(r.p)]));
  if (tg.rows.length) {
    $("t-two-h").textContent = "3. " + tg.levels[0] + " vs " + tg.levels[1] + " cars";
    $("t-two").innerHTML = tbl(["Variable", tg.levels[0] + " mean", tg.levels[1] + " mean", "Difference", "95% CI of difference", "Welch t p", "Cohen's d", "Mann-Whitney p", "Verdict"],
      tg.rows.map(r => [r.label, fmtN(r.m1, 2), fmtN(r.m2, 2), fmtSigned(r.diff, 2), fmtN(r.lo, 2) + " to " + fmtN(r.hi, 2), boldP(r.p), fmtN(r.d, 2) + " (" + r.dsize + ")", fmtP(r.pu), badge(r.p)])) +
      emptyNote("The CI for a difference that includes 0 means there is no clear difference.");
  } else { $("t-two-h").textContent = "3. Two-group comparison"; $("t-two").innerHTML = emptyNote("The Type column does not have exactly two groups."); }
  $("t-multi").innerHTML = tbl(["Variable", "Grouped by", "Groups", "ANOVA F", "ANOVA p", "Kruskal-Wallis H", "KW p", "Eta-squared", "Verdict"],
    STATS.multigroup.map(r => [r.label, r.dimLabel, r.k, fmtN(r.F, 2), boldP(r.p), fmtN(r.H, 2), fmtP(r.pk), fmtN(r.eta2, 3) + " (" + r.size + ")", badge(r.p)]));
  $("t-chi").innerHTML = tbl(["Pair", "Chi-square", "df", "Classic p", "Permutation p", "Cramér's V", "Cells with expected < 5", "Verdict"],
    STATS.chi.map(r => [r.label, fmtN(r.chi2, 2), r.dof, fmtP(r.p), boldP(r.pperm), fmtN(r.v, 2) + " (" + r.vsize + ")",
      {html: r.pctLow > 20 ? '<span class="badge warn">' + fmtN(r.pctLow, 0) + "%</span>" : fmtN(r.pctLow, 0) + "%"}, badge(r.pperm)]));
  $("t-holm").innerHTML = tbl(["Test", "Family", "Raw p", "Holm-adjusted p", "After correction"], STATS.holm.map(r =>
    [r.name, r.family, boldP(r.p), boldP(r.adj), badge(r.adj)])) +
    emptyNote(STATS.holm.filter(r => r.p < A).length + " of " + STATS.holm.length + " tests are significant before correction; " + STATS.holm.filter(r => r.adj < A).length + " after.");
}
function drawGM() {
  const v = val("gm-var"), dim = val("gm-dim"), F = vfmt(v);
  const groups = groupBy(DATA, dim).map(g => {
    const xs = g.rows.map(r => r[v]), nn = xs.length, mu = mean(xs), sdv = Math.sqrt(variance(xs)), se = nn > 1 ? sdv / Math.sqrt(nn) : NaN, tc = nn > 1 ? tCrit(nn - 1) : NaN;
    return {label:g.label, n:nn, m:mu, sd:sdv, lo:mu - tc * se, hi:mu + tc * se, xs:xs};
  });
  if (dim !== "month") groups.sort((a, b) => b.m - a.m);
  const a = anova(groups.map(g => g.xs)), c = canvas("gm-chart", 340);
  $("gm-note").innerHTML = a ? "ANOVA for " + esc(VARS[v].short.toLowerCase()) + " across " + esc(DIMS[dim].label.toLowerCase()) + ": F = " + fmtN(a.F, 2) + ", " + pEq(a.p) +
    " (" + (a.p < META.alpha ? "significant" : "not significant") + "), eta-squared = " + fmtN(a.eta2, 3) + "." : "";
  const fin = groups.filter(g => Number.isFinite(g.lo));
  if (!fin.length) return emptyMsg(c);
  const lo = minOf(fin.map(g => g.lo)), hi = maxOf(fin.map(g => g.hi)), pad = (hi - lo) * 0.08 || 1, nt = niceTicks(lo - pad, hi + pad);
  const rot = groups.length > 7, m = {l:70, r:16, t:20, b: rot ? 74 : 44}, y = lin(nt.lo, nt.hi, c.H - m.b, m.t);
  yAxis(c, m, y, nt.ticks, F, VARS[v].label);
  const overall = mean(DATA.map(r => r[v]));
  S("line", {x1:m.l, x2:c.W - m.r, y1:y(overall), y2:y(overall), stroke:"#ef4444", "stroke-dasharray":"6 4", "stroke-width":1.5}, c.svg);
  T(c.svg, c.W - m.r, y(overall) - 5, "overall mean " + vfull(v)(overall), {"text-anchor":"end", "font-size":11, fill:"#ef4444"});
  const bw = (c.W - m.l - m.r) / groups.length;
  groups.forEach((g, i) => {
    const xc = m.l + bw * (i + 0.5);
    if (Number.isFinite(g.lo)) { S("line", {x1:xc, x2:xc, y1:y(g.lo), y2:y(g.hi), stroke:"#374151", "stroke-width":2}, c.svg);
      S("line", {x1:xc - 7, x2:xc + 7, y1:y(g.lo), y2:y(g.lo), stroke:"#374151", "stroke-width":2}, c.svg);
      S("line", {x1:xc - 7, x2:xc + 7, y1:y(g.hi), y2:y(g.hi), stroke:"#374151", "stroke-width":2}, c.svg); }
    const dot = S("circle", {cx:xc, cy:y(g.m), r:6, fill:PALETTE[i % PALETTE.length], stroke:"#fff", "stroke-width":1.5}, c.svg);
    hover(dot, () => "<b>" + esc(g.label) + "</b> (n = " + g.n + ")<br>Mean: " + vfull(v)(g.m) + "<br>95% CI: " + (Number.isFinite(g.lo) ? vfull(v)(g.lo) + " to " + vfull(v)(g.hi) : "n/a") + "<br>Std dev: " + vfull(v)(g.sd));
    xLabel(c, xc, c.H - m.b + 16, short(g.label, 16) + " (" + g.n + ")", rot, 26);
  });
  xAxisLine(c, m);
}

/* ------------------------------------------------------------------ 5. regression */
let rgIndex = 0, rgMode = "resid";
function renderRegression() {
  const tabs = $("rg-tabs"); tabs.innerHTML = "";
  STATS.models.forEach((mod, i) => { const b = document.createElement("button"); b.type = "button"; b.className = "tab" + (i === rgIndex ? " on" : ""); b.textContent = "Outcome: " + mod.title;
    b.addEventListener("click", () => { rgIndex = i; renderRegression(); }); tabs.appendChild(b); });
  const m = STATS.models[rgIndex];
  const kpis = [["R²", fmtN(m.r2, 3), "adjusted " + fmtN(m.adj, 3)], ["Overall F-test", "p " + fmtP(m.Fp), "F = " + fmtN(m.F, 2)],
    ["Typical prediction error", m.key === "margin" ? fmtN(m.sigma, 2) + " pts" : fmtMoney(m.sigma), "residual std error"], ["Sales / parameters", m.n + " / " + m.k, fmtN(m.n / m.k, 1) + " sales per parameter"]];
  const coefRows = m.coefs.map(c => {
    const money = m.key === "profit", f = v => money ? fmtN(v, 0) : fmtN(v, 3);
    return [c.name, f(c.coef), f(c.se), fmtN(c.t, 2), boldP(c.p), f(c.lo) + " to " + f(c.hi), c.stdBeta === null ? "-" : fmtN(c.stdBeta, 2),
      c.vif === null ? "-" : {html: c.vif > 5 ? '<span class="badge warn">' + fmtN(c.vif, 1) + "</span>" : fmtN(c.vif, 1)}, c.kind === "const" ? "" : badge(c.p)];
  });
  const infl = m.influential.length ? tbl(["Sale", "Vehicle", "Salesperson", "Cook's distance", "Standardised residual"], m.influential.map(i => {
    const r = DATA.find(d => d.id === i.id); return [i.id, r ? r.vehicle : "", r ? r.person : "", fmtN(i.cook, 3), fmtN(i.stud, 2)]; })) : emptyNote("No sale has a Cook's distance above 4/n.");
  $("rg-body").innerHTML =
    '<div class="kpis">' + kpis.map(k => '<div class="kpi"><span>' + k[0] + "</span><b>" + k[1] + "</b><small>" + k[2] + "</small></div>").join("") + "</div>" +
    '<div class="callout"><b>What the model says (significant predictors only)</b><ul style="margin:6px 0 0">' + m.notes.map(n => "<li>" + n + "</li>").join("") + "</ul></div>" +
    "<h3>Coefficients</h3>" + tbl(["Predictor", "Coefficient", "Std error", "t", "p-value", "95% CI", "Std. beta", "VIF", "Verdict"], coefRows) +
    emptyNote("Coefficients are in " + m.unit + (m.key === "margin" ? "" : "") + ". Discount is per percentage point; list price is per $1,000. Std. beta lets you compare the numeric predictors (bigger absolute value = stronger effect).") +
    "<h3>Model diagnostics</h3>" +
    '<div class="grid"><div class="card"><div class="controls"><label>Chart <select id="rg-mode"><option value="resid">Standardised residuals vs fitted</option><option value="actual">Actual vs predicted</option></select></label></div>' +
    '<p class="note" id="rg-note"></p><div id="rg-chart" class="chart"></div></div>' +
    '<div class="card"><h4>Checks</h4>' + tbl(["Check", "Result", "Reading"], [
      ["Residual normality (Shapiro-Wilk)", "p " + fmtP(m.shapiro.p), {html: m.shapiro.p >= META.alpha ? '<span class="badge ns">fine</span>' : '<span class="badge warn">residuals not normal</span>'}],
      ["Equal spread (Breusch-Pagan)", "p " + fmtP(m.bp.p), {html: m.bp.p >= META.alpha ? '<span class="badge ns">fine</span>' : '<span class="badge warn">spread differs</span>'}],
      ["Highest VIF", fmtN(m.maxVif, 1), {html: m.maxVif > 5 ? '<span class="badge warn">overlapping predictors</span>' : '<span class="badge ns">fine</span>'}],
      ["Influential sales (Cook's D > " + fmtN(m.cookThreshold, 3) + ")", String(m.influential.length), {html: m.influential.length ? '<span class="badge warn">check them</span>' : '<span class="badge ns">none</span>'}]]) +
    "<h4>Most influential sales</h4>" + infl + "</div></div>";
  $("rg-mode").value = rgMode;
  $("rg-mode").addEventListener("input", e => { rgMode = e.target.value; drawResid(); });
  drawResid();
}
function drawResid() {
  const m = STATS.models[rgIndex], c = canvas("rg-chart", 380), actual = rgMode === "actual", thr = m.cookThreshold;
  const fm = v => m.key === "profit" ? fmtMoneyShort(v) : fmtN(v, 0) + "%";
  $("rg-note").textContent = actual ? "Points close to the dashed line are predicted well. Ringed points are influential (Cook's distance above 4/n)."
    : "Look for a random cloud around 0. A funnel or curve means the model is missing something. Beyond +/-2 is an unusual sale; ringed points are influential.";
  const xs = m.points.map(p => p.fitted), ys = m.points.map(p => actual ? p.y : p.stud);
  const lo = minOf(xs.concat(actual ? ys : [])), hi = maxOf(xs.concat(actual ? ys : [])), pad = (hi - lo) * 0.06 || 1;
  const xt = niceTicks(actual ? lo - pad : minOf(xs) - pad, actual ? hi + pad : maxOf(xs) + pad, 6);
  const yt = actual ? xt : niceTicks(Math.min(-3, minOf(ys) - 0.2), Math.max(3, maxOf(ys) + 0.2), 6);
  const mg = {l:64, r:16, t:16, b:48}, x = lin(xt.lo, xt.hi, mg.l, c.W - mg.r), y = lin(yt.lo, yt.hi, c.H - mg.b, mg.t);
  yAxis(c, mg, y, yt.ticks, actual ? fm : v => fmtN(v, 1), actual ? "Actual " + m.title : "Standardised residual");
  xt.ticks.forEach(t => { S("line", {x1:x(t), x2:x(t), y1:mg.t, y2:c.H - mg.b, stroke:GRID}, c.svg); T(c.svg, x(t), c.H - mg.b + 16, fm(t), {"text-anchor":"middle", "font-size":11, fill:TXT}); });
  T(c.svg, (mg.l + c.W - mg.r) / 2, c.H - 6, "Predicted " + m.title, {"text-anchor":"middle", "font-size":11, fill:TXT});
  if (actual) S("line", {x1:x(xt.lo), y1:y(xt.lo), x2:x(xt.hi), y2:y(xt.hi), stroke:"#111827", "stroke-dasharray":"6 4"}, c.svg);
  else { S("line", {x1:mg.l, x2:c.W - mg.r, y1:y(0), y2:y(0), stroke:"#111827"}, c.svg);
    [-2, 2].forEach(v => S("line", {x1:mg.l, x2:c.W - mg.r, y1:y(v), y2:y(v), stroke:"#ef4444", "stroke-dasharray":"4 4"}, c.svg)); }
  m.points.forEach(p => {
    const big = p.cook > thr, cx = x(p.fitted), cy = y(actual ? p.y : p.stud);
    const dot = S("circle", {cx:cx, cy:cy, r:5, fill:PALETTE[0], "fill-opacity":0.75, stroke: big ? "#ef4444" : "#fff", "stroke-width": big ? 2.5 : 1}, c.svg);
    hover(dot, () => { const r = DATA.find(d => d.id === p.id); return "<b>" + esc(p.id) + (r ? " - " + esc(r.vehicle) : "") + "</b><br>Actual: " + (m.key === "profit" ? fmtMoney(p.y) : fmtN(p.y, 2) + "%") +
      "<br>Predicted: " + (m.key === "profit" ? fmtMoney(p.fitted) : fmtN(p.fitted, 2) + "%") + "<br>Std. residual: " + fmtN(p.stud, 2) + "<br>Cook's D: " + fmtN(p.cook, 3); });
  });
  xAxisLine(c, mg);
}

/* ------------------------------------------------------------------ 6. "WHY?" diagnosis */
const WHY_DIMS = ["make", "vehicle", "person", "pay", "type", "month"];
const WHY_LABEL = {make:"Make", vehicle:"Model", person:"Salesperson", pay:"Payment method", type:"Type", month:"Month"};
const WHY_PLURAL = {make:"makes", vehicle:"models", person:"salespeople", pay:"payment methods", type:"types", month:"months"};
const fmtUnits = v => !Number.isFinite(v) ? "-" : Math.abs(v - Math.round(v)) < 1e-9 ? fmtInt(v) : fmtN(v, 1);
const fmtSUnits = v => !Number.isFinite(v) ? "-" : fmtSigned(v, Math.abs(v - Math.round(v)) < 1e-9 ? 0 : 1);
const fmtSPts = v => Number.isFinite(v) ? fmtSigned(v, 2) + " pts" : "-";
const WM = {
  units:     {label:"Units sold",                   add:true,  num:r => 1,             fmt:fmtUnits, sfmt:fmtSUnits},
  sale:      {label:"Revenue",                      add:true,  num:r => r.sale,        fmt:fmtMoney, sfmt:fmtSMoney},
  profit:    {label:"Gross profit",                 add:true,  num:r => r.profit,      fmt:fmtMoney, sfmt:fmtSMoney},
  margin:    {label:"Margin (%)",                   add:false, num:r => r.profit * 100, den:r => r.sale, fmt:fmtPct, sfmt:fmtSPts, per:r => r.margin},
  avgProfit: {label:"Gross profit per car",         add:false, num:r => r.profit,      den:r => 1, fmt:fmtMoney, sfmt:fmtSMoney, per:r => r.profit},
  avgSale:   {label:"Average sale price",           add:false, num:r => r.sale,        den:r => 1, fmt:fmtMoney, sfmt:fmtSMoney, per:r => r.sale},
  discPct:   {label:"Average discount (% of list)", add:false, num:r => r.discPct,     den:r => 1, fmt:fmtPct, sfmt:fmtSPts, per:r => r.discPct}
};
function wmVal(M, rows) {
  if (M.add) return sum(rows.map(M.num));
  const d = sum(rows.map(M.den)); return d ? sum(rows.map(M.num)) / d : NaN;
}

/* exact tests used by the diagnosis */
const lfact = k => k < 2 ? 0 : lgamma(k + 1);
function binomP(k, n, p) {                    // two-sided exact binomial test
  if (n <= 0) return 1;
  const lp = i => lfact(n) - lfact(i) - lfact(n - i) + i * Math.log(p) + (n - i) * Math.log(1 - p);
  const p0 = lp(k); let s = 0;
  for (let i = 0; i <= n; i++) { const v = lp(i); if (v <= p0 + 1e-7) s += Math.exp(v); }
  return Math.min(1, s);
}
function fisherP(a, b, c, d) {                 // two-sided Fisher exact test for [[a, b], [c, d]]
  const r1 = a + b, c1 = a + c, N = a + b + c + d;
  if (!r1 || !c1 || r1 === N || c1 === N) return 1;
  const hp = k => Math.exp(lfact(r1) + lfact(N - r1) + lfact(c1) + lfact(N - c1) - lfact(N) - lfact(k) - lfact(r1 - k) - lfact(c1 - k) - lfact(N - r1 - c1 + k));
  const p0 = hp(a); let p = 0;
  for (let k = Math.max(0, r1 + c1 - N); k <= Math.min(r1, c1); k++) { const v = hp(k); if (v <= p0 * (1 + 1e-7)) p += v; }
  return Math.min(1, p);
}
const strengthOf = p => !Number.isFinite(p) ? "weak" : p < 0.05 ? "strong" : p < 0.2 ? "some" : "weak";
const STRENGTH_BADGE = {strong:'<span class="badge sig">clear evidence</span>', some:'<span class="badge some">some evidence</span>',
                        weak:'<span class="badge weak">weak / small sample</span>', info:'<span class="badge ns">breakdown</span>'};
const pctDiff = (a, b) => b ? (a / b - 1) * 100 : NaN;
const updown = (v, up, down) => v >= 0 ? '<span class="up">' + up + "</span>" : '<span class="down">' + down + "</span>";

/* horizontal bar chart: ranking, bridges and splits */
function drawHBars(id, items, o) {
  o = o || {};
  items = items.filter(i => Number.isFinite(i.value));
  const rowH = 26, m = {l:o.left || 140, r:78, t:o.ref != null ? 24 : 8, b:8};
  const c = canvas(id, m.t + m.b + Math.max(2, items.length) * rowH);
  if (!items.length) return emptyMsg(c, o.empty);
  const vals = items.map(i => i.value).concat(Number.isFinite(o.ref) ? [o.ref] : []);
  let lo = Math.min(0, minOf(vals)), hi = Math.max(0, maxOf(vals)); if (hi === lo) hi = lo + 1;
  const x = lin(lo, hi, m.l + (lo < 0 ? 70 : 0), c.W - m.r);
  items.forEach((it, i) => {
    const y = m.t + i * rowH, x0 = x(0), x1 = x(it.value);
    T(c.svg, m.l - 8, y + rowH / 2 + 4, short(it.label, o.labelLen || 22), {"text-anchor":"end", "font-size":12, fill:"#374151", "font-weight":it.bold ? 700 : null});
    const fill = it.color || (o.signed ? (it.value >= 0 ? "#16a34a" : "#dc2626") : PALETTE[0]);
    const r = S("rect", {x:Math.min(x0, x1), y:y + 4, width:Math.max(1.5, Math.abs(x1 - x0)), height:rowH - 8, fill:fill, rx:2}, c.svg);
    hover(r, () => "<b>" + esc(it.label) + "</b><br>" + (it.tip || o.fmt(it.value)));
    if (o.onClick) { r.style.cursor = "pointer"; r.addEventListener("click", () => o.onClick(it)); }
    const right = it.value >= 0;
    T(c.svg, right ? Math.max(x0, x1) + 5 : Math.min(x0, x1) - 5, y + rowH / 2 + 4, o.fmt(it.value),
      {"text-anchor":right ? "start" : "end", "font-size":11.5, fill:"#374151", "font-weight":it.bold ? 700 : null});
  });
  S("line", {x1:x(0), x2:x(0), y1:m.t, y2:c.H - m.b, stroke:AXIS}, c.svg);
  if (Number.isFinite(o.ref)) {
    const xr = x(o.ref);
    S("line", {x1:xr, x2:xr, y1:m.t - 4, y2:c.H - m.b, stroke:"#111827", "stroke-dasharray":"4 3"}, c.svg);
    T(c.svg, xr, 13, (o.refLabel || "average") + ": " + o.fmt(o.ref), {"text-anchor":"middle", "font-size":11, fill:"#111827"});
  }
}

/* simple multi-line chart by month */
function drawLines(id, labels, series, fmt) {
  const c = canvas(id, 300), m = {l:64, r:16, t:34, b:labels.length > 8 ? 56 : 40};
  const all = [].concat(...series.map(s => s.values)).filter(Number.isFinite);
  if (!all.length) return emptyMsg(c);
  const nt = niceTicks(Math.min(0, minOf(all)), maxOf(all));
  const y = lin(nt.lo, nt.hi, c.H - m.b, m.t);
  yAxis(c, m, y, nt.ticks, fmt);
  const bw = (c.W - m.l - m.r) / labels.length, xc = i => m.l + bw * (i + 0.5);
  labels.forEach((l, i) => xLabel(c, xc(i), c.H - m.b + 16, l, labels.length > 8, 10));
  series.forEach(s => {
    let d = "", pen = false;
    s.values.forEach((v, i) => { if (!Number.isFinite(v)) { pen = false; return; } d += (pen ? "L" : "M") + xc(i) + " " + y(v); pen = true; });
    if (d) S("path", {d:d, fill:"none", stroke:s.color, "stroke-width":2.2, "stroke-dasharray":s.dash || null}, c.svg);
    s.values.forEach((v, i) => {
      if (!Number.isFinite(v)) return;
      const dot = S("circle", {cx:xc(i), cy:y(v), r:4, fill:s.color}, c.svg);
      hover(dot, () => "<b>" + esc(labels[i]) + "</b><br>" + esc(s.label) + ": " + fmt(v));
    });
  });
  xAxisLine(c, m);
  legend(c, series.map(s => ({label:s.label, color:s.color})), m.l, 16);
}

/* the core computation */
function whyGroups(dim, M) { return groupBy(DATA, dim).map(g => Object.assign(g, {key:String(g.key), value:wmVal(M, g.rows)})); }
function whyCompute() {
  const dim = val("why-dim"), metKey = val("why-met"), M = WM[metKey];
  const groups = whyGroups(dim, M);
  const A = groups.find(g => g.key === val("why-item")) || groups[0];
  const cmp = val("why-cmp"), B = cmp === "__rest" ? null : groups.find(g => g.key === cmp && g !== A) || null;
  const baseGroups = B ? [B] : groups.filter(g => g !== A);
  const baseRows = [].concat(...baseGroups.map(g => g.rows));
  const nb = Math.max(1, baseGroups.length);
  const baseVal = M.add ? sum(baseGroups.map(g => g.value)) / nb : wmVal(M, baseRows);
  const baseName = B ? B.label : M.add ? "the average of the other " + baseGroups.length + " " + WHY_PLURAL[dim]
                                        : "the other " + baseGroups.length + " " + WHY_PLURAL[dim] + " combined";
  const ranked = groups.slice().sort((a, b) => (b.value || 0) - (a.value || 0));
  return {dim, metKey, M, groups, ranked, A, B, baseGroups, baseRows, nb, baseVal, baseName,
          gap:A.value - baseVal, rank:ranked.indexOf(A) + 1};
}

/* per-sale profile: A's sales vs the comparison sales */
function whyProfile(W) {
  const a = W.A.rows, b = W.baseRows, nb = W.nb, out = {};
  const num = (k, label, f) => {
    const xa = a.map(f), xb = b.map(f), w = welch(xa, xb);
    out[k] = {label, a:mean(xa), b:mean(xb), p:w ? w.p : NaN};
  };
  num("list", "Average list price", r => r.list);
  num("discPct", "Average discount (% of list)", r => r.discPct);
  num("disc", "Average discount ($)", r => r.disc);
  num("sale", "Average sale price", r => r.sale);
  num("cost", "Average dealer cost", r => r.cost);
  num("profit", "Gross profit per car", r => r.profit);
  num("margin", "Margin per sale (%)", r => r.margin);
  const share = (k, label, test) => {
    const ka = a.filter(test).length, kb = b.filter(test).length;
    out[k] = {label, a:a.length ? ka / a.length * 100 : NaN, b:b.length ? kb / b.length * 100 : NaN,
              p:fisherP(ka, a.length - ka, kb, b.length - kb), share:true};
  };
  if (W.dim !== "type") [...new Set(DATA.map(r => r.type))].sort().slice(0, 1).forEach(t => share("type_" + t, "Share " + t, r => r.type === t));
  if (W.dim !== "pay") [...new Set(DATA.map(r => r.pay))].sort().forEach(t => share("pay_" + t, "Share paid by " + t, r => r.pay === t));
  const uA = a.length, uB = b.length / nb;
  out.units = {label:"Units sold" + (W.B ? "" : " (per " + WHY_LABEL[W.dim].toLowerCase() + ")"), a:uA, b:uB,
               p:binomP(uA, uA + b.length, 1 / (nb + 1)), units:true};
  return out;
}
const comp = (W, rows, k) => mean(rows.map(r => r[k]));

/* gap bridge: what the gap is made of */
function whyBridge(W) {
  const A = W.A.rows, Bm = W.baseRows, uA = A.length, uB = Bm.length / W.nb, k = W.metKey;
  const L = (lbl, v, tip) => ({label:lbl, value:v, tip:tip});
  if (k === "units") return {note:"Units are a count, so the gap is simply cars sold. See where they come from on the right.",
    items:[{label:W.A.label, value:uA, color:"#f97316", bold:true}, {label:W.B ? W.B.label : "Comparison average", value:uB, color:"#94a3b8"}], signed:false, fmt:fmtUnits};
  if (k === "sale") {
    const pA = comp(W, A, "sale"), pB = comp(W, Bm, "sale");
    return {note:"Revenue = cars sold x price per car. The two effects add up to the total gap.", signed:true, fmt:fmtSMoney, items:[
      L((uA >= uB ? "More" : "Fewer") + " cars sold", (uA - uB) * pB, fmtUnits(uA) + " vs " + fmtUnits(uB) + " cars, valued at the comparison price " + fmtMoney(pB)),
      L((pA >= pB ? "Higher" : "Lower") + " price per car", (pA - pB) * uA, fmtMoney(pA) + " vs " + fmtMoney(pB) + " per car, x " + uA + " cars"),
      {label:"Total gap", value:W.gap, color:"#475569", bold:true}]};
  }
  if (k === "profit" || k === "avgProfit" || k === "avgSale") {
    const m = key => [comp(W, A, key), comp(W, Bm, key)];
    const [lA, lB] = m("list"), [dA, dB] = m("disc"), [cA, cB] = m("cost"), [gA, gB] = m("profit");
    const mult = k === "profit" ? uA : 1, per = k === "profit" ? " x " + uA + " cars" : " per car";
    const items = [];
    if (k === "profit") items.push(L((uA >= uB ? "More" : "Fewer") + " cars sold", (uA - uB) * gB, fmtUnits(uA) + " vs " + fmtUnits(uB) + " cars at the comparison profit per car " + fmtMoney(gB)));
    items.push(L((lA >= lB ? "Higher" : "Lower") + " list price", (lA - lB) * mult, fmtMoney(lA) + " vs " + fmtMoney(lB) + per));
    items.push(L((dA >= dB ? "Bigger" : "Smaller") + " discounts", -(dA - dB) * mult, fmtMoney(dA) + " vs " + fmtMoney(dB) + per));
    if (k !== "avgSale") items.push(L((cA >= cB ? "Higher" : "Lower") + " dealer cost", -(cA - cB) * mult, fmtMoney(cA) + " vs " + fmtMoney(cB) + per));
    items.push({label:"Total gap", value:W.gap, color:"#475569", bold:true});
    return {signed:true, fmt:fmtSMoney, items:items, note:k === "avgSale" ? "Sale price = list price - discount." :
      "Gross profit = list price - discount - dealer cost" + (k === "profit" ? ", times cars sold" : "") + ". The pieces add up to the total gap."};
  }
  // margin and discount %: mix vs rate, split by the chosen dimension
  const s = whySplit(W, val("why-by")), mix = sum(s.map(x => x.mix)), rate = sum(s.map(x => x.rate));
  return {signed:true, fmt:W.M.sfmt, note:"Mix = selling a different blend of " + WHY_PLURAL[val("why-by")] + "; rate = a different " +
    W.M.label.toLowerCase() + " within the same " + WHY_PLURAL[val("why-by")] + ". They add up to the total gap.",
    items:[L("Different mix of " + WHY_PLURAL[val("why-by")], mix), L("Different rate within each", rate),
           {label:"Total gap", value:W.gap, color:"#475569", bold:true}]};
}

/* where the gap comes from: contribution of each sub-group (adds up exactly to the gap) */
function whySplit(W, by) {
  const M = W.M, subs = groupBy(DATA, by).map(g => g.key);
  const get = DIMS[by].get, inS = (rows, s) => rows.filter(r => get(r) === s);
  if (M.add) {
    return subs.map(s => {
      const a = wmVal(M, inS(W.A.rows, s)), b = sum(W.baseGroups.map(g => wmVal(M, inS(g.rows, s)))) / W.nb;
      return {label:String(s), value:a - b, tip:esc(W.A.label) + ": " + M.fmt(a) + "<br>Comparison: " + M.fmt(b)};
    });
  }
  const dA = sum(W.A.rows.map(M.den)), dB = sum(W.baseRows.map(M.den)), mB = W.baseVal;
  return subs.map(s => {
    const ra = inS(W.A.rows, s), rb = inS(W.baseRows, s);
    const wA = dA ? sum(ra.map(M.den)) / dA : 0, wB = dB ? sum(rb.map(M.den)) / dB : 0;
    const mBs = rb.length ? wmVal(M, rb) : mB, mAs = ra.length ? wmVal(M, ra) : mBs;
    const mix = (wA - wB) * (mBs - mB), rate = wA * (mAs - mBs);
    return {label:String(s), value:mix + rate, mix:mix, rate:rate,
            tip:esc(W.A.label) + ": " + M.fmt(ra.length ? mAs : NaN) + " on " + fmtPct(wA * 100) + " of its sales<br>Comparison: " +
                M.fmt(rb.length ? mBs : NaN) + " on " + fmtPct(wB * 100) + "<br>Mix effect " + M.sfmt(mix) + ", rate effect " + M.sfmt(rate)};
  });
}

/* plain-English reasons */
function monthsInfo(rows) {
  const have = new Set(rows.map(r => r.ym)), full = ALL_MONTHS.filter(m => !m.partial);
  const missing = full.filter(m => !have.has(m.ym));
  let run = [], best = [];
  full.forEach(m => { if (!have.has(m.ym)) { run.push(m); if (run.length > best.length) best = run.slice(); } else run = []; });
  const last = rows.reduce((x, r) => r.date > x ? r.date : x, "");
  return {active:full.filter(m => have.has(m.ym)).length, total:full.length, missing, gap:best, last};
}
function whyReasons(W, P, split) {
  const R = [], A = W.A, dim = W.dim, M = W.M, higher = W.gap >= 0, k = W.metKey;
  const nm = "<b>" + esc(A.label) + "</b>", cmpWord = W.B ? esc(W.B.label) : "the others";
  const u = P.units, uDiff = u.a - u.b;
  // 1. volume
  {
    const word = uDiff >= 0 ? "more" : "fewer";
    R.push({s:strengthOf(u.p), w:Math.abs(uDiff) / Math.max(1, u.b) * (W.M.add ? 3 : 1),
      html:nm + " sold " + updown(uDiff, fmtUnits(u.a) + " cars", fmtUnits(u.a) + " cars") + " vs " + fmtUnits(u.b) + " for " + (W.B ? cmpWord : "a typical " + WHY_LABEL[dim].toLowerCase()) +
        " (" + fmtSigned(pctDiff(u.a, u.b), 0) + "%, " + word + " than equal shares would give; " + pEq(u.p) + ")."});
  }
  // 2. volume vs price split for money totals
  if (k === "sale" || k === "profit") {
    const br = whyBridge(W).items, vol = br[0].value, rest = W.gap - vol;
    const main = Math.abs(vol) >= Math.abs(rest) ? "volume" : "per-car value";
    R.push({s:"strong", w:2.5, html:"Of the " + M.sfmt(W.gap) + " gap, " + M.sfmt(vol) + " comes from the <b>number of cars</b> and " +
      M.sfmt(rest) + " from <b>" + (k === "sale" ? "price" : "profit") + " per car</b>, so this is mainly a <b>" + main + "</b> story."});
  }
  // 3. price positioning
  const lp = P.list, lpd = pctDiff(lp.a, lp.b);
  if (Math.abs(lpd) >= 5) {
    let why = "";
    if (dim !== "person" && dim !== "month" && dim !== "pay") {
      if (lpd > 0 && uDiff < 0) why = " A more expensive car usually has fewer buyers (hypothesis: check demand and stock).";
      if (lpd < 0 && uDiff > 0) why = " A cheaper car usually reaches more buyers (hypothesis).";
      if (lpd > 0 && uDiff > 0 && (k === "sale" || k === "profit")) why = " Each sale is worth more, which adds to the total.";
    }
    R.push({s:strengthOf(lp.p), w:Math.abs(lpd) / 15, html:nm + " is " + updown(lpd, Math.abs(lpd).toFixed(0) + "% pricier", Math.abs(lpd).toFixed(0) + "% cheaper") +
      " than " + cmpWord + " (average list " + fmtMoney(lp.a) + " vs " + fmtMoney(lp.b) + "; " + pEq(lp.p) + ")." + why});
  }
  // 4. discounting
  const dp = P.discPct, dd2 = dp.a - dp.b;
  if (Math.abs(dd2) >= 0.4) {
    let why = "";
    if (dd2 > 0 && uDiff > 0) why = " Heavier discounting may be helping volume.";
    if (dd2 < 0 && uDiff < 0 && dim !== "month") why = " Lighter discounting may be holding volume back.";
    if (dd2 > 0 && P.profit.a < P.profit.b) why += " It also eats into profit per car.";
    R.push({s:strengthOf(dp.p), w:Math.abs(dd2) / 1.5, html:nm + " gives " + updown(-dd2, "smaller", "bigger") + " discounts: " +
      fmtPct(dp.a) + " of list vs " + fmtPct(dp.b) + " (" + fmtMoney(P.disc.a) + " vs " + fmtMoney(P.disc.b) + " per car; " + pEq(dp.p) + ")." + why});
  }
  // 5. profit per car
  const pp = P.profit, ppd = pp.a - pp.b;
  if (Math.abs(pctDiff(pp.a, pp.b)) >= 8) {
    R.push({s:strengthOf(pp.p), w:Math.abs(pctDiff(pp.a, pp.b)) / 20, html:"Gross profit per car is " + updown(ppd, "higher", "lower") + ": " +
      fmtMoney(pp.a) + " vs " + fmtMoney(pp.b) + " (margin " + fmtPct(P.margin.a) + " vs " + fmtPct(P.margin.b) + "; " + pEq(pp.p) + ")."});
  }
  // 6. who sells it / what they sell
  if (dim !== "person") {
    const cnt = {}; A.rows.forEach(r => cnt[r.person] = (cnt[r.person] || 0) + 1);
    const people = Object.keys(cnt).sort((x, y) => cnt[y] - cnt[x]), top = people[0];
    const allP = new Set(DATA.map(r => r.person)).size;
    const typical = mean(W.baseGroups.map(g => new Set(g.rows.map(r => r.person)).size));
    if (top) {
      const ka = cnt[top], kb = W.baseRows.filter(r => r.person === top).length;
      const p = fisherP(ka, A.rows.length - ka, kb, W.baseRows.length - kb), shA = ka / A.rows.length * 100, shB = W.baseRows.length ? kb / W.baseRows.length * 100 : NaN;
      R.push({s:Math.abs(shA - shB) >= 15 ? strengthOf(p) : "weak", w:Math.abs(shA - shB) / 25 + Math.abs(people.length - typical) / 3,
        html:"Sold by " + people.length + " of " + allP + " salespeople (" + (W.B ? esc(W.B.label) + ": " : "typical: ") + fmt1(typical) + "). <b>" + esc(top) +
          "</b> made " + fmtN(shA, 0) + "% of its sales vs " + fmtN(shB, 0) + "% of " + (W.B ? cmpWord + "'s" : "the others'") + " (" + pEq(p) + ")." +
          (people.length < typical - 0.9 && uDiff < 0 ? " Fewer salespeople are selling it, which may be limiting volume." : "")});
    }
  } else {
    const mk = {}, mo = {}; A.rows.forEach(r => mk[r.make] = (mk[r.make] || 0) + 1); W.baseRows.forEach(r => mo[r.make] = (mo[r.make] || 0) + 1);
    let best = null;
    Object.keys(Object.assign({}, mk, mo)).forEach(m2 => {
      const ka = mk[m2] || 0, kb = mo[m2] || 0, d = ka / Math.max(1, A.rows.length) - kb / Math.max(1, W.baseRows.length);
      if (!best || Math.abs(d) > Math.abs(best.d)) best = {m:m2, d, ka, kb};
    });
    if (best) {
      const p = fisherP(best.ka, A.rows.length - best.ka, best.kb, W.baseRows.length - best.kb);
      R.push({s:strengthOf(p), w:Math.abs(best.d) * 4, html:nm + "'s sales are " + fmtN(best.ka / Math.max(1, A.rows.length) * 100, 0) + "% <b>" + esc(best.m) +
        "</b> vs " + fmtN(best.kb / Math.max(1, W.baseRows.length) * 100, 0) + "% for " + cmpWord + " (" + pEq(p) + "): the car mix differs."});
    }
  }
  // 7. timing gaps
  if (dim !== "month") {
    const mi = monthsInfo(A.rows), typical = mean(W.baseGroups.map(g => monthsInfo(g.rows).active));
    if (mi.missing.length) {
      const gapTxt = mi.gap.length >= 2 ? " including " + mi.gap.length + " months in a row (" + mi.gap[0].ml + " to " + mi.gap[mi.gap.length - 1].ml + ")" : "";
      R.push({s:mi.missing.length >= 3 && uDiff < 0 ? "some" : "weak", w:mi.missing.length / 3,
        html:nm + " sold in only " + mi.active + " of " + mi.total + " full months, with no sales in " + mi.missing.length + gapTxt + " (" +
          (W.B ? esc(W.B.label) + " sold in " + fmt1(typical) + " months" : "the others sold in " + fmt1(typical) + " months on average") + "). Last sale " + esc(mi.last) + "." + (uDiff < 0 && mi.missing.length >= 2 ? " Worth checking whether it was in stock and advertised in those months." : "")});
    }
  }
  // 8. mix of new/used and payment
  Object.keys(P).filter(k2 => P[k2].share).forEach(k2 => {
    const q = P[k2], d = q.a - q.b;
    if (Math.abs(d) >= 15) R.push({s:strengthOf(q.p), w:Math.abs(d) / 30,
      html:esc(q.label) + ": " + fmtN(q.a, 0) + "% for " + nm + " vs " + fmtN(q.b, 0) + "% for " + cmpWord + " (" + pEq(q.p) + ")."});
  });
  // 9. biggest single contributor
  const by = val("why-by"), sorted = split.slice().sort((x, y) => Math.abs(y.value) - Math.abs(x.value));
  if (sorted.length && Math.abs(W.gap) > 0) {
    const t = sorted[0], share = t.value / W.gap * 100;
    R.push({s:"info", w:1, html:"Biggest single " + WHY_LABEL[by].toLowerCase() + " behind the gap: <b>" + esc(t.label) + "</b> (" + M.sfmt(t.value) +
      (Number.isFinite(share) && Math.abs(share) < 1000 ? ", " + fmtN(share, 0) + "% of the gap" : "") + ")."});
  }
  const order = {strong:0, some:1, info:2, weak:3};
  return R.sort((x, y) => order[x.s] - order[y.s] || y.w - x.w);
}

/* rendering */
const WHY = {last:null};
function whyFillItems(pick) {
  const dim = val("why-dim"), M = WM[val("why-met")], groups = whyGroups(dim, M);
  const keep = val("why-item"), sorted = groups.slice().sort((a, b) => (a.value || 0) - (b.value || 0));
  fillSelect("why-item", groups.map(g => [g.key, g.label + "  (" + M.fmt(g.value) + ")"]));
  $("why-item").value = pick === "worst" ? sorted[0].key : pick === "best" ? sorted[sorted.length - 1].key :
                        groups.some(g => g.key === keep) ? keep : sorted[0].key;
  whyFillCmp();
}
function whyFillCmp() {
  const dim = val("why-dim"), keep = val("why-cmp"), item = val("why-item");
  const groups = groupBy(DATA, dim).filter(g => String(g.key) !== item);
  fillSelect("why-cmp", [["__rest", "Average of all the others"]].concat(groups.map(g => [String(g.key), g.label])));
  $("why-cmp").value = groups.some(g => String(g.key) === keep) ? keep : "__rest";
  const byKeep = val("why-by");
  const bys = WHY_DIMS.filter(d => d !== dim && !(dim === "vehicle" && d === "make"));
  fillSelect("why-by", bys.map(d => [d, WHY_LABEL[d]]));
  $("why-by").value = bys.includes(byKeep) ? byKeep : (dim === "person" ? "make" : "person");
}
function renderWhy() {
  const W = whyCompute(), M = W.M, A = W.A;
  if (W.groups.length < 2) { $("why-head").textContent = "Only one group: nothing to compare."; return; }
  const P = whyProfile(W), split = whySplit(W, val("why-by"));
  const higher = W.gap >= 0, rel = pctDiff(A.value, W.baseVal);
  // headline
  let sig = "";
  if (M.add) sig = " Units test vs " + (W.B ? esc(W.B.label) : "equal shares") + ": " + pEq(P.units.p) + ".";
  else { const w = welch(A.rows.map(M.per), W.baseRows.map(M.per)); sig = " Per-sale difference: " + pEq(w ? w.p : NaN) + (A.rows.length < 5 ? " (only " + A.rows.length + " sales, so treat with care)" : "") + "."; }
  $("why-head").innerHTML = "<b>" + esc(A.label) + "</b> ranks <b>#" + W.rank + " of " + W.groups.length + "</b> " + WHY_PLURAL[W.dim] + " on " +
    esc(M.label.toLowerCase()) + ": <b>" + M.fmt(A.value) + "</b> vs " + M.fmt(W.baseVal) + " for " + esc(W.baseName) + ", " +
    updown(W.gap, M.sfmt(W.gap) + " higher" , M.sfmt(W.gap) + " lower") + (Number.isFinite(rel) && Math.abs(rel) < 1e4 ? " (" + fmtSigned(rel, 0) + "%)" : "") + "." + sig +
    (W.dim === "month" && ALL_MONTHS.some(m => m.partial && m.ml === A.key) ? " <i>This month is only partly recorded.</i>" : "");
  // ranking
  $("why-rank-note").textContent = "(click a bar to diagnose it)";
  drawHBars("why-rank", W.ranked.map(g => ({label:g.label, value:g.value, bold:g === A,
      color:g === A ? "#f97316" : (W.B && g === W.B) ? "#a855f7" : PALETTE[0], tip:M.fmt(g.value) + " (" + g.rows.length + " sales)", key:g.key})),
    {fmt:M.fmt, ref:M.add && !W.B ? mean(W.groups.map(g => g.value)) : (M.add ? NaN : wmVal(M, DATA)), refLabel:M.add ? "average" : "all sales",
     onClick:it => { $("why-item").value = it.key; whyFillCmp(); safe("why", renderWhy); }});
  // trend
  if (W.dim === "month") { const c = canvas("why-trend", 120); emptyMsg(c, "Pick something other than Month under 'Look at' to see a trend."); }
  else {
    const labels = ALL_MONTHS.map(m => m.ml + (m.partial ? "*" : ""));
    const inM = (rows, ym) => rows.filter(r => r.ym === ym);
    const aVals = ALL_MONTHS.map(m => { const r = inM(A.rows, m.ym); return M.add ? wmVal(M, r) : (r.length ? wmVal(M, r) : NaN); });
    const bVals = ALL_MONTHS.map(m => M.add ? sum(W.baseGroups.map(g => wmVal(M, inM(g.rows, m.ym)))) / W.nb : (inM(W.baseRows, m.ym).length ? wmVal(M, inM(W.baseRows, m.ym)) : NaN));
    drawLines("why-trend", labels, [{label:A.label, color:"#f97316", values:aVals}, {label:W.B ? W.B.label : "Comparison average", color:"#64748b", dash:"5 4", values:bVals}], M.fmt);
  }
  // reasons
  const reasons = whyReasons(W, P, split);
  $("why-reasons").innerHTML = reasons.map(r => '<li class="' + r.s + '">' + STRENGTH_BADGE[r.s] + r.html + "</li>").join("") ||
    "<li>No clear differences found.</li>";
  // bridge
  const br = whyBridge(W);
  $("why-bridge-note").textContent = br.note;
  drawHBars("why-bridge", br.items, {fmt:br.fmt, signed:br.signed});
  // split
  const by = val("why-by");
  $("why-split-note").textContent = "Each bar is that " + WHY_LABEL[by].toLowerCase() + "'s contribution to the gap of " + M.sfmt(W.gap) +
    "; together they add up to it. Green pushes " + esc(A.label) + " up, red pulls it down.";
  drawHBars("why-split", split.sort((x, y) => y.value - x.value), {fmt:M.sfmt, signed:true});
  // profile table
  const order = ["units", "list", "discPct", "disc", "sale", "cost", "profit", "margin"].concat(Object.keys(P).filter(k => P[k].share));
  const f = (k, v) => P[k].units ? fmtUnits(v) : P[k].share || k === "discPct" || k === "margin" ? fmtPct(v) : fmtMoney(v);
  const sf = (k, v) => P[k].units ? fmtSUnits(v) : P[k].share || k === "discPct" || k === "margin" ? fmtSPts(v) : fmtSMoney(v);
  $("why-profile").innerHTML = tbl(["Measure", A.label + " (" + A.rows.length + " sales)", (W.B ? W.B.label : "Comparison") + " (" + W.baseRows.length + " sales)", "Difference", "p-value", "Verdict"],
    order.map(k => [P[k].label, f(k, P[k].a), f(k, P[k].b), {html:'<span class="' + (P[k].a >= P[k].b ? "up" : "down") + '">' + esc(sf(k, P[k].a - P[k].b)) + "</span>"}, boldP(P[k].p), badge(P[k].p)]));
  WHY.last = {W, P, split, reasons, br};
  if (document.getElementById("cb-ctx-label")) chatCtxLabel();
}
function whyText() {
  const L = WHY.last; if (!L) return "";
  const {W, P, split, reasons, br} = L, M = W.M;
  const strip = h => { const d = document.createElement("div"); d.innerHTML = h; return d.textContent; };
  const lines = ["Report view: " + WHY_LABEL[W.dim] + " = " + W.A.label + ", measure = " + M.label + ", compared with " + W.baseName + ".",
    strip($("why-head").innerHTML), "", "Likely reasons found by the report:"];
  reasons.forEach(r => lines.push("- [" + r.s + "] " + strip(r.html)));
  lines.push("", "Gap bridge:"); br.items.forEach(i => lines.push("- " + i.label + ": " + br.fmt(i.value)));
  lines.push("", "Contribution by " + WHY_LABEL[val("why-by")].toLowerCase() + ":"); split.forEach(s => lines.push("- " + s.label + ": " + M.sfmt(s.value)));
  lines.push("", "Profile (" + W.A.label + " vs comparison, p-value):");
  Object.keys(P).forEach(k => lines.push("- " + P[k].label + ": " + fmtN(P[k].a, 2) + " vs " + fmtN(P[k].b, 2) + " (p=" + fmtP(P[k].p) + ")"));
  return lines.join("\n");
}
function setupWhy() {
  fillSelect("why-dim", WHY_DIMS.map(d => [d, WHY_LABEL[d]]), "make");
  fillSelect("why-met", Object.keys(WM).map(k => [k, WM[k].label]), "units");
  whyFillItems("worst");
  $("why-dim").addEventListener("input", () => { whyFillItems("worst"); safe("why", renderWhy); });
  $("why-met").addEventListener("input", () => { whyFillItems(); safe("why", renderWhy); });
  $("why-item").addEventListener("input", () => { whyFillCmp(); safe("why", renderWhy); });
  ["why-cmp", "why-by"].forEach(id => $(id).addEventListener("input", () => safe("why", renderWhy)));
  $("why-top").addEventListener("click", () => { whyFillItems("best"); safe("why", renderWhy); });
  $("why-bottom").addEventListener("click", () => { whyFillItems("worst"); safe("why", renderWhy); });
  $("why-drill").addEventListener("click", () => {
    const W = WHY.last && WHY.last.W; if (!W) return;
    dd.path = [{dim:W.dim, key:W.A.key}]; ddNextDim(); renderDrill();
    $("dd-card").scrollIntoView({behavior:"smooth", block:"start"});
  });
  $("why-ask").addEventListener("click", () => {
    const W = WHY.last && WHY.last.W; if (!W) return;
    const q = "Why does " + W.A.label + " (" + WHY_LABEL[W.dim].toLowerCase() + ") have " + (W.gap >= 0 ? "higher" : "lower") + " " +
      W.M.label.toLowerCase() + " than " + (W.B ? W.B.label : "the other " + WHY_PLURAL[W.dim]) + "? Give the main reasons and what we could do about it.";
    chatSend(q, whyText());
  });
}

/* ------------------------------------------------------------------ 7. AI chatbot (Gemini) */
const AI = {served:/^https?:$/.test(location.protocol), ready:false, problem:null, model:AI_INFO.model,
            history:[], busy:false, ctrl:null, pending:null};
const CHAT_KEY = "salesChat:" + location.host + location.pathname;
const FU_TAG = "<<followups>>", ERR_TAG = "<<error>>";
function inlineMd(s) {
  return esc(s).replace(/`([^`]+)`/g, "<code>$1</code>").replace(/\*\*([^*]+)\*\*/g, "<b>$1</b>")
    .replace(/(^|[^*\w])\*([^*\s][^*]*?)\*(?!\w)/g, "$1<i>$2</i>").replace(/(^|\s)_([^_]+)_(?=\s|$|[.,;:!?)])/g, "$1<i>$2</i>");
}
function mdToHtml(md) {
  const lines = String(md).replace(/\r/g, "").split("\n"), out = []; let i = 0, list = null;
  const close = () => { if (list) { out.push("</" + list + ">"); list = null; } };
  const isRow = s => /^\s*\|.*\|\s*$/.test(s), cells = s => s.trim().replace(/^\|/, "").replace(/\|$/, "").split("|").map(c => c.trim());
  while (i < lines.length) {
    const l = lines[i]; let m;
    if (/^\s*```/.test(l)) { close(); const buf = []; i++; while (i < lines.length && !/^\s*```/.test(lines[i])) buf.push(lines[i++]); i++;
      out.push("<pre><code>" + esc(buf.join("\n")) + "</code></pre>"); continue; }
    if (isRow(l) && i + 1 < lines.length && /^\s*\|[\s:|-]+\|\s*$/.test(lines[i + 1])) {
      close(); const head = cells(l); i += 2; const body = [];
      while (i < lines.length && isRow(lines[i])) body.push(cells(lines[i++]));
      out.push('<div class="table-wrap"><table><thead><tr>' + head.map(h => "<th>" + inlineMd(h) + "</th>").join("") + "</tr></thead><tbody>" +
        body.map(r => "<tr>" + r.map(c => "<td>" + inlineMd(c) + "</td>").join("") + "</tr>").join("") + "</tbody></table></div>");
      continue;
    }
    if ((m = l.match(/^(#{1,6})\s+(.*)$/))) { close(); const h = Math.min(4, m[1].length + 1); out.push("<h" + h + ">" + inlineMd(m[2]) + "</h" + h + ">"); i++; continue; }
    if ((m = l.match(/^\s*[-*•]\s+(.*)$/))) { if (list !== "ul") { close(); out.push("<ul>"); list = "ul"; } out.push("<li>" + inlineMd(m[1]) + "</li>"); i++; continue; }
    if ((m = l.match(/^\s*\d+[.)]\s+(.*)$/))) { if (list !== "ol") { close(); out.push("<ol>"); list = "ol"; } out.push("<li>" + inlineMd(m[1]) + "</li>"); i++; continue; }
    if (/^\s*(-{3,}|\*{3,})\s*$/.test(l)) { close(); out.push("<hr>"); i++; continue; }
    if (!l.trim()) { close(); i++; continue; }
    close(); out.push("<p>" + inlineMd(l) + "</p>"); i++;
  }
  close(); return out.join("");
}
/* split a (possibly half-streamed) answer into the text, the follow-up questions and any error */
function splitAnswer(text) {
  let err = null, body = text;
  const e = body.indexOf(ERR_TAG);
  if (e >= 0) { err = body.slice(e + ERR_TAG.length).trim(); body = body.slice(0, e); }
  let ups = [];
  const f = body.indexOf(FU_TAG);
  if (f >= 0) { ups = body.slice(f + FU_TAG.length).split("|").map(s => s.trim()).filter(Boolean).slice(0, 3); body = body.slice(0, f); }
  else { const j = body.lastIndexOf("<<"); if (j >= 0 && FU_TAG.startsWith(body.slice(j))) body = body.slice(0, j); }   // tag still arriving
  return {body:body.trimEnd(), ups, err};
}
const nowTime = () => new Date().toLocaleTimeString([], {hour:"2-digit", minute:"2-digit"});
function chatScroll() { const m = $("cb-msgs"); m.scrollTop = m.scrollHeight; }
function chatBubble(role, html, meta) {
  const row = document.createElement("div"); row.className = "cb-row " + role;
  row.innerHTML = (role !== "user" ? '<div class="cb-avatar">✦</div>' : "") + '<div class="cb-col"><div class="cb-bubble"></div><div class="cb-meta"></div></div>';
  row.querySelector(".cb-bubble").innerHTML = html;
  row.querySelector(".cb-meta").textContent = meta == null ? nowTime() : meta;
  $("cb-msgs").appendChild(row); chatScroll(); return row;
}
function chatChips(row, qs, cls) {
  if (!qs.length) return;
  const box = document.createElement("div"); box.className = "cb-ups" + (cls ? " " + cls : "");
  qs.forEach(q => { const b = document.createElement("button"); b.type = "button"; b.textContent = q; b.addEventListener("click", () => chatSend(q)); box.appendChild(b); });
  row.after(box); chatScroll();
}
function chatCopyAction(row, text) {
  const b = document.createElement("button"); b.type = "button"; b.textContent = "Copy";
  b.addEventListener("click", () => copyText(text).then(ok => { b.textContent = ok ? "Copied" : "Copy failed"; setTimeout(() => b.textContent = "Copy", 1500); }));
  row.querySelector(".cb-meta").appendChild(b);
}
function chatSave() { try { localStorage.setItem(CHAT_KEY, JSON.stringify(AI.history.slice(-40))); } catch (e) { /* private mode */ } }
function chatLoad() { try { const h = JSON.parse(localStorage.getItem(CHAT_KEY) || "[]"); return Array.isArray(h) ? h : []; } catch (e) { return []; } }
function chatSuggestions() {
  const by = (dim, f) => groupBy(DATA, dim).map(g => ({k:g.label, v:f(g.rows)})).sort((a, b) => b.v - a.v);
  const mk = by("make", r => r.length), vh = by("vehicle", r => r.length), ps = by("person", r => sum(r.map(x => x.profit)));
  const out = [];
  if (mk.length > 1) out.push("Why does " + mk[0].k + " sell more cars than " + mk[mk.length - 1].k + "?");
  if (vh.length > 1) out.push("Why is the " + vh[vh.length - 1].k + " selling so few units?");
  if (ps.length > 1) out.push("Why does " + ps[0].k + " make more profit than " + ps[ps.length - 1].k + "?");
  out.push("Which month was weakest, and why?", "Are discounts actually helping us sell more cars?", "What 3 changes would raise gross profit most?");
  return out;
}
function chatWelcome(withChips) {
  const row = chatBubble("bot", mdToHtml("Hi! I'm your **sales AI analyst**. I've read all " + DATA.length + " sales in this report, " +
    "plus the statistics and regression results.\n\nAsk me **why** a make, model, salesperson or month sells more or less than the others, " +
    "or what to do about it. Tick **Include my Why? panel view** below to have me explain exactly what you're looking at."), "");
  if (withChips) chatChips(row, chatSuggestions().slice(0, 4), "welcome");
}
function chatRestore() {
  const h = chatLoad(); if (!h.length) return;
  const d = document.createElement("div"); d.className = "cb-divider"; d.textContent = "Earlier conversation"; $("cb-msgs").appendChild(d);
  h.forEach(m => {
    if (m.role === "user") chatBubble("user", esc(m.shown || m.content) + (m.ctx ? '<div class="cb-ctxnote">📊 with my Why? panel view</div>' : ""), m.t || "");
    else { const r = chatBubble("bot", mdToHtml(m.content), (m.t || "") + (m.model ? " · " + m.model : "")); chatCopyAction(r, m.content); }
  });
  AI.history = h;
}
function chatOpen(show) {
  $("cb-panel").classList.toggle("open", show); $("cb-launch").style.display = show ? "none" : "";
  if (show) setTimeout(() => { chatScroll(); $("cb-input").focus(); }, 50);
}
function chatBusy(on) {
  AI.busy = on; const b = $("cb-send");
  b.classList.toggle("stop", on); b.textContent = on ? "■" : "➤"; b.title = on ? "Stop the answer" : "Send";
}
function chatCtxLabel() {
  const L = WHY.last; if (!L) return;
  $("cb-ctx-label").textContent = "Include my Why? panel view (" + L.W.A.label + ", " + L.W.M.label.toLowerCase() + ")";
}
function chatOfflineText() {
  return !AI.served
    ? "I can't answer live because this report was opened as a file.\n\nTo chat with me, start it from Terminal with your Gemini key set:\n\n`export GEMINI_API_KEY=\"your-key\"`\n\n`python3 sales_db_report.py --serve`\n\nOr click **Copy question + data** below and paste it into gemini.google.com."
    : "**I'm not connected to Gemini yet:** " + (AI.problem || "the local server did not answer.");
}
async function chatSend(q, extra) {
  q = (q || "").trim(); if (!q || AI.busy) return;
  chatOpen(true);
  if (!extra && $("cb-ctx").checked && WHY.last) extra = whyText();
  $("cb-input").value = ""; chatAutosize();
  document.querySelectorAll(".cb-ups").forEach(x => x.remove());
  chatBubble("user", esc(q) + (extra ? '<div class="cb-ctxnote">📊 with my Why? panel view</div>' : ""));
  if (!AI.served || !AI.ready) { chatBubble("bot err", mdToHtml(chatOfflineText())); AI.pending = {q, extra}; return; }
  const content = q + (extra ? "\n\n<diagnosis_from_the_report>\n" + extra + "\n</diagnosis_from_the_report>" : "");
  chatBusy(true);
  const row = chatBubble("bot", '<div class="cb-typing"><span></span><span></span><span></span></div>', "thinking…");
  const bubble = row.querySelector(".cb-bubble");
  let text = "", stopped = false, lost = null;
  AI.ctrl = new AbortController();
  try {
    const res = await fetch("/api/ask", {method:"POST", headers:{"Content-Type":"application/json"}, signal:AI.ctrl.signal,
      body:JSON.stringify({context:AI_INFO.context, messages:AI.history.map(m => ({role:m.role, content:m.content})).concat([{role:"user", content:content}])})});
    if (!res.ok) text = ERR_TAG + "Error " + res.status + ": " + await res.text();
    else {
      const reader = res.body.getReader(), dec = new TextDecoder();
      row.querySelector(".cb-meta").textContent = "typing…";
      for (;;) {
        const r = await reader.read(); if (r.done) break;
        text += dec.decode(r.value, {stream:true});
        const p = splitAnswer(text); if (p.body) { bubble.innerHTML = mdToHtml(p.body); chatScroll(); }
      }
      text += dec.decode();
    }
  } catch (e) {
    if (e.name === "AbortError") stopped = true;
    else lost = "Lost the connection to the local server (" + e.message + "). Try again in a moment.";
  }
  const p = splitAnswer(text);
  const err = p.err || lost;
  bubble.innerHTML = mdToHtml((p.body || (err || stopped ? "" : "_No answer received._")) + (stopped ? "\n\n_(stopped)_" : "")) || "";
  if (!p.body && !stopped) row.remove();
  else { row.querySelector(".cb-meta").textContent = nowTime() + " · " + AI.model; chatCopyAction(row, p.body); }
  if (err) chatBubble("bot err", mdToHtml(err));
  if (p.body && !err && !stopped) {
    const t = nowTime();
    AI.history.push({role:"user", content:content, shown:q, ctx:!!extra, t:t}, {role:"assistant", content:p.body, model:AI.model, t:t});
    chatSave();
    chatChips(row, p.ups);
  }
  chatBusy(false);
}
function chatAutosize() { const t = $("cb-input"); t.style.height = "auto"; t.style.height = Math.min(140, t.scrollHeight) + "px"; }
function copyText(text) {
  const fallback = () => { const t = document.createElement("textarea"); t.value = text; document.body.appendChild(t); t.select();
    let ok = false; try { ok = document.execCommand("copy"); } catch (e) { ok = false; } t.remove(); return Promise.resolve(ok); };
  return navigator.clipboard && window.isSecureContext ? navigator.clipboard.writeText(text).then(() => true, fallback) : fallback();
}
function chatPrompt(q, extra) {
  return "You are a sales analyst for my car dealership. Answer my question using the data briefing below. Quote numbers, separate what " +
    "the data shows from hypotheses, and mention small samples.\n\n" + AI_INFO.context + (extra ? "\n\n## Diagnosis from the report\n" + extra : "") +
    "\n\n## My question\n" + q;
}
async function chatCheck() {
  const st = $("cb-status"), dot = $("cb-dot");
  const set = (txt, on) => { st.textContent = txt; dot.classList.toggle("on", on); };
  if (!AI.served) { set("Offline: opened as a file", false); return; }
  let res = null;
  try {
    res = await fetch("/api/health");
    const h = await res.json();
    AI.ready = h.ready; AI.problem = h.problem; AI.model = h.model || AI.model;
    set(h.ready ? "Gemini · " + AI.model : "Not connected: setup needed", h.ready);
  } catch (e) {
    AI.problem = !res ? "the chatbot function could not be reached (" + e.message + ")."
      : res.status === 404 ? "the chatbot function /api/health was not found (404). The api folder was not deployed as Vercel functions: check that api/ask.py and api/health.py are in the repository, and the Root Directory setting."
      : res.status === 401 || res.status === 403 || res.redirected ? "the site's Deployment Protection blocked the chatbot (" + res.status + "). Sign in to Vercel in this browser, or adjust Deployment Protection."
      : "the chatbot function failed (error " + res.status + "). On Vercel: Deployments → this deployment → Logs. On your Mac: check the Terminal running --serve.";
    set("Chatbot function not reachable", false);
  }
}
function setupAsk() {
  $("cb-launch").addEventListener("click", () => chatOpen(true));
  $("cb-close").addEventListener("click", () => chatOpen(false));
  $("cb-big").addEventListener("click", () => { $("cb-panel").classList.toggle("big"); chatScroll(); });
  $("cb-new").addEventListener("click", () => {
    if (AI.busy && AI.ctrl) AI.ctrl.abort();
    AI.history = []; chatSave(); $("cb-msgs").innerHTML = ""; chatWelcome(true);
  });
  $("cb-send").addEventListener("click", () => { if (AI.busy) { if (AI.ctrl) AI.ctrl.abort(); } else chatSend($("cb-input").value); });
  $("cb-input").addEventListener("input", chatAutosize);
  $("cb-input").addEventListener("keydown", e => { if (e.key === "Enter" && !e.shiftKey) { e.preventDefault(); if (!AI.busy) chatSend($("cb-input").value); } });
  document.addEventListener("keydown", e => { if (e.key === "Escape" && $("cb-panel").classList.contains("open")) chatOpen(false); });
  $("cb-copy").addEventListener("click", () => {
    const typed = $("cb-input").value.trim(), q = typed || (AI.pending && AI.pending.q) || "Why do some makes and models sell much more than others?";
    const extra = typed ? ($("cb-ctx").checked && WHY.last ? whyText() : null) : (AI.pending ? AI.pending.extra : null);
    copyText(chatPrompt(q, extra)).then(ok => { $("cb-note").textContent = ok ? "Copied: paste it into gemini.google.com" : "Copy failed"; });
  });
  document.querySelectorAll('a[href="#ask"]').forEach(a => a.addEventListener("click", e => { e.preventDefault(); chatOpen(true); }));
  chatWelcome(!chatLoad().length); chatRestore(); chatCtxLabel(); chatCheck();
}

/* ------------------------------------------------------------------ wiring */
function fillSelect(id, opts, def) { const s = $(id); s.innerHTML = opts.map(o => '<option value="' + o[0] + '">' + esc(o[1]) + "</option>").join(""); if (def !== undefined) s.value = def; }
const REDRAW = {bridge:drawBridge, gm:drawGM, rg:() => drawResid(), dd:renderDrill, dx:renderDx};
function safe(name, fn) { try { fn(); } catch (e) { console.error(name, e); const el = document.createElement("p"); el.className = "note"; el.textContent = "Could not draw " + name + ": " + e.message; document.body.appendChild(el); } }
function renderAll() { safe("findings", renderFindings); safe("bridge", drawBridge); safe("drill", renderDrill); safe("explorer", renderDx);
  safe("tests", renderTests); safe("group means", drawGM); safe("regression", renderRegression); safe("why", renderWhy); }
function setup() {
  fillSelect("vb-month", ALL_MONTHS.map(m => [m.ym, m.mfull + (m.partial ? " (partial month)" : "")]), META.topYm);
  fillSelect("vb-met", [["sale", "Revenue"], ["profit", "Gross profit"], ["units", "Units sold"]], "sale");
  fillSelect("vb-dim", ["make", "type", "person", "pay", "vehicle"].map(k => [k, DIMS[k].label]), "make");
  fillSelect("vb-base", [["avgFull", "Average of the other full months"], ["avgAll", "Average of all other months"], ["prev", "Previous month"]], "avgFull");
  $("vb-card").addEventListener("input", () => safe("bridge", drawBridge));
  fillSelect("dd-met", Object.keys(METRICS).map(k => [k, METRICS[k].label]), "sale");
  $("dd-dim").addEventListener("input", e => { dd.dim = e.target.value; renderDrill(); });
  $("dd-met").addEventListener("input", () => safe("drill", renderDrill));
  $("dd-reset").addEventListener("click", () => { dd.path = []; dd.dim = "month"; renderDrill(); });
  fillSelect("dx-color", [["none", "None"]].concat(DX_COLOR_DIMS.map(k => [k, DIMS[k].label])), "type");
  fillSelect("dx-fdim", [["none", "(all sales)"]].concat(DX_COLOR_DIMS.map(k => [k, DIMS[k].label])), "none"); dxFillValues();
  fillSelect("dx-bands", [3, 4, 5, 6].map(k => [k, String(k)]), 4);
  fillSelect("dx-by", ["person", "make", "type", "pay", "vehicle"].map(k => [k, DIMS[k].label]), "person");
  const maxDisc = Math.ceil(maxOf(DATA.map(r => r.discPct)) * 4) / 4, sorted = DATA.map(r => r.discPct).sort((a, b) => a - b);
  $("dx-cap").max = maxDisc; $("dx-cap").value = Math.min(maxDisc, Math.round(quantile(sorted, 0.75) * 4) / 4);
  $("dx-fdim").addEventListener("input", () => { dxFillValues(); safe("explorer", renderDx); });
  ["dx-color", "dx-fval", "dx-sep", "dx-bands", "dx-cap", "dx-by"].forEach(id => $(id).addEventListener("input", () => safe("explorer", renderDx)));
  fillSelect("gm-var", ["discPct", "margin", "profit", "sale", "list", "disc"].map(k => [k, VARS[k].label]), "margin");
  fillSelect("gm-dim", ["person", "make", "pay", "type", "vehicle", "month"].map(k => [k, DIMS[k].label]), "person");
  ["gm-var", "gm-dim"].forEach(id => $(id).addEventListener("input", () => safe("group means", drawGM)));
  safe("why setup", setupWhy); safe("ask setup", setupAsk);
  renderAll();
}
let resizeTimer = null;
window.addEventListener("resize", () => { clearTimeout(resizeTimer); resizeTimer = setTimeout(() => { safe("bridge", drawBridge); safe("drill", renderDrill); safe("explorer", renderDx); safe("group means", drawGM); safe("regression", drawResid); safe("why", renderWhy); }, 150); });
setup();
</script>
</body>
</html>
"""

# ----------------------------------------------------------------------------
# 8. SAVE THE PAGE, PRINT A SHORT SUMMARY
# ----------------------------------------------------------------------------
ai_json = json.dumps({"context": AI_CONTEXT, "model": AI_MODEL}).replace("</", "<\\/")
page = (PAGE.replace("__RECORDS_JSON__", records_json)
            .replace("__STATS_JSON__", stats_json)
            .replace("__AI_JSON__", ai_json))
output = folder / "sales_db_report.html"
output.write_text(page, encoding="utf-8")

print(f"Report saved to {output}  ({n} sales, {n_tests} tests, {len(models)} regression models)\n")
print("KEY FINDINGS")
for f in findings:
    print(" -", plain(f))
print()


# ----------------------------------------------------------------------------
# 9. THE AI ANALYST (Google Gemini). Only runs with --serve or --ask.
# ----------------------------------------------------------------------------
FOLLOWUP_TAG = "<<followups>>"


def ai_client():
    """Returns (client, None) or (None, reason it cannot be used)."""
    try:
        from google import genai
    except ImportError:
        return None, "the Gemini package is not installed. Run:  pip install google-genai"
    key = os.environ.get("GEMINI_API_KEY") or os.environ.get("GOOGLE_API_KEY")
    if not key:
        return None, ("no Gemini API key found. Stop the script, run  export GEMINI_API_KEY=\"your-key\"  "
                      "and start it again with --serve")
    try:
        return genai.Client(api_key=key), None
    except Exception as e:
        return None, f"could not set up the Gemini client ({e})"


def pick_fallback_model(client):
    """If the chosen model is not available to this key, use the first Flash model that can chat."""
    names = []
    for m in client.models.list():
        actions = m.supported_actions or []
        if "generateContent" in actions:
            names.append(m.name.split("/", 1)[-1])
    for want in ("flash-latest", "flash", "pro"):
        for nm in names:
            if want in nm and "image" not in nm and "tts" not in nm and "live" not in nm and "embedding" not in nm:
                return nm
    return None


def check_key(client):
    """Cheap call (no tokens) that confirms the key works and the model exists, before the first question."""
    global AI_MODEL
    from google.genai import errors
    try:
        client.models.get(model=AI_MODEL)
        return client, None
    except errors.ClientError as e:
        if e.code == 404:
            try:
                other = pick_fallback_model(client)
            except Exception:
                other = None
            if other:
                print(f"Model {AI_MODEL} is not available to this key; using {other} instead.")
                AI_MODEL = other
                return client, None
            return None, f"model {AI_MODEL} is not available to this key; choose one with --model"
        if e.code in (400, 401, 403):
            return None, (f"Gemini rejected the API key ({e.message}). Check GEMINI_API_KEY, "
                          "or create a new key at aistudio.google.com")
        return None, f"Gemini API error {e.code}: {e.message}"
    except errors.ServerError:
        return client, None              # Google-side hiccup: let the first question try again
    except Exception:
        return client, None              # offline right now: the first question will report it


def ai_stream(client, messages):
    """Yields the answer text piece by piece. messages: [{"role": "user"|"assistant", "content": str}]"""
    from google.genai import errors, types
    contents = [types.Content(role="user" if m["role"] == "user" else "model", parts=[types.Part(text=m["content"])])
                for m in messages]
    config = types.GenerateContentConfig(system_instruction=AI_SYSTEM + "\n\n" + AI_CONTEXT)
    last = None
    try:
        for chunk in client.models.generate_content_stream(model=AI_MODEL, contents=contents, config=config):
            last = chunk
            try:
                text = chunk.text
            except Exception:            # a chunk with no text part
                text = None
            if text:
                yield text
        reason = None
        if last is not None and last.candidates:
            reason = last.candidates[0].finish_reason
        blocked = last is not None and last.prompt_feedback and last.prompt_feedback.block_reason
        if blocked:
            yield "\n\n_Gemini declined to answer this question. Try rephrasing it._"
        elif reason == types.FinishReason.MAX_TOKENS:
            yield "\n\n_(Answer cut off at the length limit. Ask for a shorter answer or a follow-up.)_"
        elif reason in (types.FinishReason.SAFETY, types.FinishReason.PROHIBITED_CONTENT, types.FinishReason.BLOCKLIST):
            yield "\n\n_Gemini stopped this answer for safety reasons. Try rephrasing the question._"
    except errors.ClientError as e:
        if e.code == 429:
            yield ("<<error>>**Gemini's usage limit was reached** (free keys allow only a few requests per minute). "
                   "Wait a minute and ask again.")
        elif e.code in (400, 401, 403) and "key" in str(e.message).lower():
            yield ("<<error>>**Gemini rejected the API key.** Set a valid key in the Terminal before starting the script:\n\n"
                   "`export GEMINI_API_KEY=\"your-key\"`\n\nthen run `python3 sales_db_report.py --serve` again.")
        elif e.code == 404:
            yield f"<<error>>**Model `{AI_MODEL}` was not found** for this key. Start the script with another `--model`."
        else:
            yield f"<<error>>**Gemini API error {e.code}:** {e.message}"
    except errors.ServerError as e:
        yield f"<<error>>**Gemini is having problems right now** (error {e.code}). Try again in a moment."
    except Exception as e:
        yield f"<<error>>**Could not get an answer from Gemini:** {e}"


def clean_messages(raw_msgs, extra=None):
    """Validate the chat history sent by the browser: alternating user/assistant text, ending with the user."""
    msgs = []
    for m in raw_msgs if isinstance(raw_msgs, list) else []:
        if not isinstance(m, dict) or m.get("role") not in ("user", "assistant"):
            continue
        text = str(m.get("content", ""))[:20000].strip()
        if not text:
            continue
        if msgs and msgs[-1]["role"] == m["role"]:
            msgs[-1]["content"] += "\n\n" + text
        else:
            msgs.append({"role": m["role"], "content": text})
    while msgs and msgs[0]["role"] != "user":
        msgs.pop(0)
    if not msgs or msgs[-1]["role"] != "user":
        return None
    if len(msgs) > 20:                           # keep the last few exchanges only
        msgs = msgs[-19:]                        # odd count, so it starts with a user turn
    if extra:
        msgs[-1]["content"] += "\n\n<diagnosis_from_the_report>\n" + str(extra)[:20000] + "\n</diagnosis_from_the_report>"
    return msgs


def serve():
    from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
    client, problem = ai_client()
    if client is not None:
        client, problem = check_key(client)
    page_bytes = page.encode("utf-8")

    class Handler(BaseHTTPRequestHandler):
        def log_message(self, fmt, *a):
            pass

        def _send(self, code, body, ctype):
            self.send_response(code)
            self.send_header("Content-Type", ctype)
            self.send_header("Content-Length", str(len(body)))
            self.send_header("Cache-Control", "no-store")
            self.end_headers()
            self.wfile.write(body)

        def do_GET(self):
            path = self.path.split("?")[0]
            if path in ("/", "/index.html", "/sales_db_report.html"):
                self._send(200, page_bytes, "text/html; charset=utf-8")
            elif path == "/api/health":
                body = {"ready": client is not None, "model": AI_MODEL, "problem": problem}
                self._send(200, json.dumps(body).encode(), "application/json")
            else:
                self._send(404, b"not found", "text/plain")

        def do_POST(self):
            if self.path != "/api/ask":
                return self._send(404, b"not found", "text/plain")
            origin = self.headers.get("Origin")
            if origin is not None and origin != f"http://{self.headers.get('Host', '')}":
                return self._send(403, b"forbidden", "text/plain")   # only this report may use the key
            try:
                length = min(int(self.headers.get("Content-Length", 0)), 2_000_000)
                req = json.loads(self.rfile.read(length) or b"{}")
            except (ValueError, json.JSONDecodeError):
                return self._send(400, b"bad request", "text/plain")
            msgs = clean_messages(req.get("messages"), req.get("extra"))
            if not msgs:
                return self._send(400, "Ask a question first.".encode(), "text/plain; charset=utf-8")
            if client is None:
                return self._send(200, f"<<error>>**The AI is not available:** {problem}".encode(), "text/plain; charset=utf-8")
            question = msgs[-1]["content"].split("\n")[0][:90]
            print(f"  AI question: {question}")
            self.send_response(200)
            self.send_header("Content-Type", "text/plain; charset=utf-8")
            self.send_header("Cache-Control", "no-store")
            self.end_headers()
            try:
                for piece in ai_stream(client, msgs):
                    self.wfile.write(piece.encode("utf-8"))
                    self.wfile.flush()
            except (BrokenPipeError, ConnectionResetError):
                print("  (browser closed the answer before it finished)")

    httpd = ThreadingHTTPServer(("127.0.0.1", args.port), Handler)
    url = f"http://127.0.0.1:{args.port}/"
    print(f"Report with live AI answers: {url}")
    print(f"AI model: {AI_MODEL}" + ("" if client else f"   (NOT READY: {problem})"))
    print("Press Ctrl+C to stop.\n")
    if not args.no_open:
        webbrowser.open(url)
    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        print("\nStopped.")


if args.ask:
    client, problem = ai_client()
    if client is None:
        sys.exit(problem)
    client, problem = check_key(client)
    if client is None:
        sys.exit(problem)
    print(f"Q: {args.ask}   (Gemini model {AI_MODEL})\n")
    answer = "".join(ai_stream(client, [{"role": "user", "content": args.ask}])).replace("<<error>>", "")
    body, _, ups = answer.partition("<<followups>>")
    print(body.strip())
    if ups.strip():
        print("\nYou could also ask:")
        for q in ups.split("|"):
            if q.strip():
                print("  -", q.strip())
elif args.serve:
    serve()
elif not args.no_open:
    webbrowser.open(output.as_uri())
