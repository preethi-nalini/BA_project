"""
Car dealer sales: PRESCRIPTIVE analysis report  ("what should we do?").

What you get (one self-contained HTML file that opens in your browser):
  * Recommendations summary that updates whenever you change an assumption.
  * Shared assumptions panel: how customers react to smaller discounts, what a manager review costs, etc.
  * Discount-policy optimiser: the discount cap with the highest expected profit (overall, by type or by make).
  * Deal-approval threshold tool: which deals a manager should review, using the low-margin risk model.
  * Stock-mix optimiser: how many cars of each make and type to buy for a given budget (integer optimisation).
  * Policy comparison: simulates next quarter under each policy and compares profit and risk.
  * Target setting: next-quarter targets per salesperson at a chosen chance of success, plus a goal seek.
  * Tornado chart: which assumptions matter most, and whether any of them flips the decision.

How to run (Terminal, inside the folder that holds this file and car_dealer_sales.xlsx):
    pip install pandas openpyxl numpy scipy
    python3 sales_prescriptive_report.py

IMPORTANT: the data only contains deals that closed. It says nothing about customers who walked away,
so how customers react to smaller discounts is an ASSUMPTION you set in the report, not a measured fact.
"""
import html as htmllib
import contextlib
import json
import math
import os
import re
import sys
import webbrowser
from pathlib import Path

import numpy as np
import pandas as pd
from scipy.optimize import Bounds, LinearConstraint, milp

# Default assumptions (all can be changed in the report)
DEFAULT_K = 10.0          # % of affected deals lost for each percentage point of discount removed
DEFAULT_REVIEW_COST = 100.0   # $ cost of one manager review (time and delay)
DEFAULT_SUCCESS = 50.0    # % of reviewed low-margin deals that the manager brings up to the margin line
DEFAULT_DELAY_LOSS = 2.0  # % of reviewed deals lost because the review slows the sale down
LOW_LINES = [6.0, 8.0, 10.0, 12.0]
DEFAULT_LINE = 8.0
RIDGE = 1.0

# ----------------------------------------------------------------------------
# 1. READ THE EXCEL FILE
# ----------------------------------------------------------------------------
folder = Path(__file__).parent
excel_file = folder / "car_dealer_sales.xlsx"
raw = pd.read_excel(excel_file, sheet_name="Sales")
raw = raw[raw["Sale ID"].astype(str).str.startswith("S")].reset_index(drop=True)
raw["Date"] = pd.to_datetime(raw["Date"])
df = pd.DataFrame({
    "id": raw["Sale ID"].astype(str), "date": raw["Date"], "person": raw["Salesperson"].astype(str),
    "make": raw["Make"].astype(str), "model": raw["Model"].astype(str), "type": raw["Type"].astype(str),
    "pay": raw["Payment"].astype(str), "cost": raw["Dealer Cost ($)"].astype(float),
    "list": raw["List Price ($)"].astype(float), "disc": raw["Discount ($)"].astype(float),
    "sale": raw["Sale Price ($)"].astype(float), "profit": raw["Gross Profit ($)"].astype(float),
}).sort_values("date").reset_index(drop=True)
df["vehicle"] = df["make"] + " " + df["model"]
df["margin"] = df["profit"] / df["sale"] * 100
df["discPct"] = df["disc"] / df["list"] * 100
df["ym"] = df["date"].dt.year * 100 + df["date"].dt.month
n = len(df)

max_date = df["date"].max()
year_start = pd.Timestamp(year=max_date.year, month=1, day=1)
ytd_days = (max_date - year_start).days + 1      # days covered by the data (from 1 January)
ANNUAL = 365 / ytd_days                          # scales "over the data period" to "per year"
partial = max_date.day < max_date.days_in_month
periods = pd.period_range(df["date"].min().to_period("M"), max_date.to_period("M"), freq="M")
full_periods = periods[:-1] if partial else periods
month_units = [int((df["date"].dt.to_period("M") == p).sum()) for p in full_periods]
next_q_start = (max_date.to_period("Q") + 1).start_time
next_q_end = (max_date.to_period("Q") + 1).end_time
next_q_label = f"Q{next_q_start.quarter} {next_q_start.year}"
next_q_days = (next_q_end.normalize() - next_q_start).days + 1
HORIZON_DAYS = {m: int(math.floor(m * 365 / 12 + 0.5)) for m in (3, 6)}


def clean(o):
    if isinstance(o, dict):
        return {str(k): clean(v) for k, v in o.items()}
    if isinstance(o, (list, tuple, np.ndarray)):
        return [clean(v) for v in o]
    if isinstance(o, np.bool_):
        return bool(o)
    if isinstance(o, np.integer):
        return int(o)
    if isinstance(o, (np.floating, float)):
        f = float(o)
        return f if math.isfinite(f) else None
    return o


def money(v):
    return ("-" if v < 0 else "") + f"${abs(v):,.0f}"


# ----------------------------------------------------------------------------
# 2. LOW-MARGIN RISK FOR EVERY PAST DEAL (from the predictive report's logistic model)
#    Leave-one-out: each deal's risk comes from a model that never saw that deal,
#    so the approval tool is judged on honest, out-of-sample risk scores.
# ----------------------------------------------------------------------------
def ref_level(col):
    counts = df[col].value_counts()
    return sorted(counts[counts == counts.max()].index)[0]


def cat_term(key):
    ref = ref_level(key)
    return {"kind": "cat", "key": key, "levels": [v for v in sorted(df[key].unique()) if v != ref]}


TERMS = [{"kind": "num", "key": "discPct"}, {"kind": "num", "key": "list"}, cat_term("type"), cat_term("make")]


def design(d, stdz):
    cols = [np.ones(len(d))]
    for t in TERMS:
        if t["kind"] == "num":
            m, s = stdz[t["key"]]
            cols.append((d[t["key"]].to_numpy() - m) / s)
        else:
            cols += [(d[t["key"]] == lv).astype(float).to_numpy() for lv in t["levels"]]
    return np.column_stack(cols)


def stdz_of(d):
    return {t["key"]: (float(d[t["key"]].mean()), float(d[t["key"]].std(ddof=0))) for t in TERMS if t["kind"] == "num"}


def fit_logit(X, y, lam=RIDGE):
    beta = np.zeros(X.shape[1])
    pen = np.full(X.shape[1], lam)
    pen[0] = 0.0
    for _ in range(100):
        p = 1 / (1 + np.exp(-(X @ beta)))
        step = np.linalg.solve((X.T * (p * (1 - p))) @ X + np.diag(pen), X.T @ (y - p) - pen * beta)
        beta += step
        if np.abs(step).max() < 1e-10:
            break
    return beta


def auc(y, p):
    from scipy.stats import rankdata
    r = rankdata(p)
    n1 = int(y.sum())
    n0 = len(y) - n1
    return float((r[y == 1].sum() - n1 * (n1 + 1) / 2) / (n1 * n0)) if n1 and n0 else float("nan")


approval = {}
for line in LOW_LINES:
    low = (df["margin"] < line).to_numpy()
    p = np.zeros(n)
    for i in range(n):
        tr = df.drop(index=i)
        sz = stdz_of(tr)
        b = fit_logit(design(tr, sz), low[tr.index.to_numpy()].astype(int))
        p[i] = 1 / (1 + np.exp(-(design(df.iloc[[i]], sz) @ b)[0]))
    shortfall = np.where(low, line / 100 * df["sale"].to_numpy() - df["profit"].to_numpy(), 0.0)
    approval[f"{line:g}"] = {"line": line, "p": p, "low": low, "short": shortfall, "auc": auc(low.astype(int), p),
                             "nLow": int(low.sum())}

# ----------------------------------------------------------------------------
# 3. PYTHON VERSIONS OF THE DECISIONS (for the console summary and to cross-check the report)
# ----------------------------------------------------------------------------
D, L, C, PR = df["discPct"].to_numpy(), df["list"].to_numpy(), df["cost"].to_numpy(), df["profit"].to_numpy()
CAP_MAX = math.ceil(D.max() * 10) / 10
CAPS = [round(c / 10, 1) for c in range(int(round(CAP_MAX * 10)), -1, -1)]   # high to low: ties keep the higher cap


def cap_gain(cap, k):
    """Expected change in profit over the data period if discounts above `cap` are cut back to it.
    A deal whose discount is cut by `delta` points is lost with probability min(1, k * delta)."""
    delta = np.maximum(0.0, D - cap)
    lost = np.minimum(1.0, k * delta)
    return float(np.where(delta > 0, (1 - lost) * (PR + delta / 100 * L) - PR, 0.0).sum())


def best_cap(k):
    best = (None, 0.0)
    for c in CAPS:
        g = cap_gain(c, k)
        if g > best[1] + 1e-6:
            best = (c, g)
    return best


def approval_net(a, t, cost, succ, delay):
    flag = a["p"] >= t - 1e-12
    net = np.where(flag, (1 - delay) * (PR + np.where(a["low"], succ * a["short"], 0.0)) - PR - cost, 0.0)
    return float(net.sum()), int(flag.sum()), int((flag & a["low"]).sum())


def best_threshold(a, cost, succ, delay):
    best = (None, 0.0)
    for j in range(100, -1, -1):
        t = j / 100
        v = approval_net(a, t, cost, succ, delay)[0]
        if v > best[1] + 1e-6:
            best = (t, v)
    return best


stock_base = []
for (mk, tp), g in df.groupby(["make", "type"]):
    stock_base.append({"make": mk, "type": tp, "n": int(len(g)), "cost": float(g["cost"].mean()),
                       "profit": float(g["profit"].mean()), "rate": len(g) / ytd_days})


def stock_items(months, mult):
    days = HORIZON_DAYS[months]
    return [dict(s, demand=s["rate"] * days * mult, U=int(math.floor(s["rate"] * days * mult + 0.5))) for s in stock_base]


@contextlib.contextmanager
def quiet_solver():
    """scipy's bundled HiGHS solver sometimes prints internal debug lines; hide them."""
    sys.stdout.flush()
    saved = os.dup(1)
    with open(os.devnull, "w") as devnull:
        os.dup2(devnull.fileno(), 1)
        try:
            yield
        finally:
            sys.stdout.flush()
            os.dup2(saved, 1)
            os.close(saved)


def milp_stock(items, budget, share):
    """Integer programme: maximise expected profit subject to the budget and (optionally) a max budget share per make."""
    cost = np.array([i["cost"] for i in items])
    rows, ub = [cost], [budget]
    if share:
        for mk in sorted({i["make"] for i in items}):
            rows.append(cost * np.array([i["make"] == mk for i in items], dtype=float))
            ub.append(share * budget)
    with quiet_solver():
        res = milp(-np.array([i["profit"] for i in items]), integrality=np.ones(len(items)),
                   bounds=Bounds(0, [i["U"] for i in items]),
                   constraints=LinearConstraint(np.array(rows), -np.inf, np.array(ub)))
    if not res.success:
        raise RuntimeError(f"Stock optimisation failed: {res.message}")
    return np.round(res.x).astype(int), float(-res.fun)


items3 = stock_items(3, 1.0)
default_budget = int(round(0.75 * sum(i["cost"] * i["U"] for i in items3) / 10000) * 10000)
x_def, p_def = milp_stock(items3, default_budget, 0)
k0 = DEFAULT_K / 100
cap_def = best_cap(k0)
appr_def = best_threshold(approval[f"{DEFAULT_LINE:g}"], DEFAULT_REVIEW_COST, DEFAULT_SUCCESS / 100, DEFAULT_DELAY_LOSS / 100)

# Grid of milp solutions, used by the test script to check the browser's optimiser
milp_checks = []
for months in (3, 6):
    for mult in (0.8, 1.0, 1.2):
        its = stock_items(months, mult)
        full_cost = sum(i["cost"] * i["U"] for i in its)
        for frac in (0.25, 0.5, 0.75):
            for share in (0, 0.4):
                b = round(full_cost * frac / 5000) * 5000
                x, pv = milp_stock(its, b, share)
                milp_checks.append({"months": months, "mult": mult, "budget": b, "share": share, "profit": pv, "x": x})

# ----------------------------------------------------------------------------
# 4. DATA FOR THE BROWSER
# ----------------------------------------------------------------------------
records = [{"id": r.id, "date": r.date.strftime("%Y-%m-%d"), "person": r.person, "make": r.make, "model": r.model,
            "vehicle": r.vehicle, "type": r.type, "pay": r.pay, "cost": r.cost, "list": r.list, "disc": r.disc,
            "sale": r.sale, "profit": r.profit, "margin": r.margin, "discPct": r.discPct} for r in df.itertuples()]
payload = clean({
    "meta": {"n": n, "minDate": df["date"].min().strftime("%d %b %Y"), "maxDate": max_date.strftime("%d %b %Y"),
             "ytdDays": ytd_days, "annual": ANNUAL, "capMax": CAP_MAX, "monthUnits": month_units,
             "nFullMonths": len(full_periods), "nextQLabel": next_q_label, "nextQDays": next_q_days,
             "horizonDays": HORIZON_DAYS, "defaultBudget": default_budget,
             "defaults": {"k": DEFAULT_K, "reviewCost": DEFAULT_REVIEW_COST, "success": DEFAULT_SUCCESS,
                          "delayLoss": DEFAULT_DELAY_LOSS, "line": f"{DEFAULT_LINE:g}"},
             "lines": [f"{v:g}" for v in LOW_LINES]},
    "approval": approval, "stock": stock_base,
    "check": {"capBest": cap_def[0], "capGain": cap_def[1], "apT": appr_def[0], "apNet": appr_def[1],
              "milp": milp_checks},
})
records_json = json.dumps(clean(records), separators=(",", ":")).replace("</", "<\\/")
payload_json = json.dumps(payload, separators=(",", ":")).replace("</", "<\\/")

# ----------------------------------------------------------------------------
# 5. THE REPORT PAGE (HTML + CSS + JavaScript)
# ----------------------------------------------------------------------------
PAGE = r"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Car Dealer Sales - Prescriptive Analysis</title>
<style>
  :root { --ink:#1f2937; --mute:#6b7280; --brand:#1f3864; --accent:#2563eb; --line:#e5e7eb; }
  * { box-sizing: border-box; }
  body { font-family: -apple-system, "Segoe UI", Roboto, Arial, sans-serif; margin:0; background:#f3f5f9; color:var(--ink); line-height:1.45; }
  header { background:var(--brand); color:#fff; padding:24px 32px 16px; }
  header h1 { margin:0 0 4px; font-size:25px; }
  header p { margin:0 0 10px; opacity:.85; font-size:14px; }
  nav a { color:#fff; margin-right:16px; font-size:14px; text-decoration:none; border-bottom:1px solid rgba(255,255,255,.5); }
  main { max-width:1300px; margin:0 auto; padding:18px 20px 80px; }
  section { margin-bottom:34px; }
  h2 { border-left:5px solid var(--accent); padding-left:10px; margin:28px 0 12px; }
  h3 { margin:20px 0 6px; }
  h4 { margin:0 0 6px; font-size:16px; }
  .note { margin:0 0 8px; font-size:13px; color:var(--mute); }
  .card { background:#fff; border-radius:10px; padding:14px 16px; box-shadow:0 1px 3px rgba(0,0,0,.08); min-width:0; margin-bottom:18px; }
  .grid { display:grid; grid-template-columns:repeat(auto-fit,minmax(480px,1fr)); gap:18px; }
  .grid .card { margin-bottom:0; }
  .controls { display:flex; flex-wrap:wrap; gap:8px 16px; align-items:center; margin:4px 0 10px; font-size:13px; color:var(--mute); }
  .controls label { display:inline-flex; gap:6px; align-items:center; }
  select, button.btn, input[type=number] { font:inherit; font-size:13px; padding:4px 8px; border:1px solid #cbd5e1; border-radius:6px; background:#fff; color:var(--ink); }
  input[type=number] { width:120px; }
  input[type=range] { vertical-align:middle; width:170px; }
  button.btn { cursor:pointer; }
  button.btn:hover { border-color:var(--accent); color:var(--accent); }
  .chart svg { display:block; max-width:100%; }
  .kpis { display:grid; grid-template-columns:repeat(auto-fit,minmax(180px,1fr)); gap:10px; margin:6px 0 12px; }
  .kpi { background:#f8fafc; border:1px solid var(--line); border-radius:8px; padding:9px 12px; }
  .kpi span { display:block; font-size:11.5px; color:var(--mute); text-transform:uppercase; letter-spacing:.04em; }
  .kpi b { font-size:19px; }
  .kpi small { display:block; color:var(--mute); font-size:12px; }
  .kpi.hl { background:#eff6ff; border-color:#bfdbfe; }
  .table-wrap { overflow-x:auto; border:1px solid var(--line); border-radius:8px; margin-bottom:10px; background:#fff; }
  table { border-collapse:collapse; width:100%; font-size:13px; }
  th { background:var(--brand); color:#fff; padding:7px 10px; text-align:right; white-space:nowrap; }
  td { padding:6px 10px; text-align:right; border-bottom:1px solid var(--line); white-space:nowrap; }
  th:first-child, td:first-child { text-align:left; }
  tr.key td { background:#eef4ff; font-weight:600; }
  tbody tr:hover td { background:#f9fafb; }
  .badge { display:inline-block; padding:1px 9px; border-radius:999px; font-size:12px; font-weight:600; }
  .badge.good { background:#dcfce7; color:#166534; }
  .badge.ns { background:#f1f5f9; color:#475569; }
  .badge.warn { background:#ffedd5; color:#9a3412; }
  .callout { background:#eff6ff; border-left:4px solid var(--accent); padding:10px 14px; border-radius:6px; font-size:14px; margin:10px 0; }
  .callout.warn { background:#fff7ed; border-left-color:#f97316; }
  .assume { display:grid; grid-template-columns:repeat(auto-fit,minmax(230px,1fr)); gap:12px 22px; }
  .assume label { display:block; font-size:12px; font-weight:600; color:var(--mute); text-transform:uppercase; letter-spacing:.04em; margin-bottom:4px; }
  .assume input[type=range] { width:100%; }
  .assume small { display:block; font-size:12px; color:var(--mute); margin-top:2px; }
  .recs { display:grid; grid-template-columns:repeat(auto-fit,minmax(360px,1fr)); gap:14px; }
  .rec { background:#fff; border-radius:10px; padding:14px 16px; box-shadow:0 1px 3px rgba(0,0,0,.08); border-top:4px solid var(--accent); }
  .rec h4 { margin:0 0 6px; }
  .rec p { margin:0 0 6px; font-size:14px; }
  .rec .conf { font-size:12.5px; color:var(--mute); }
  .rec.warn { border-top-color:#f97316; }
  .rec.good { border-top-color:#10b981; }
  #tip { position:fixed; display:none; pointer-events:none; z-index:50; background:#111827; color:#fff; font-size:12.5px; padding:7px 10px;
         border-radius:6px; max-width:320px; box-shadow:0 4px 12px rgba(0,0,0,.25); }
  dl { margin:0; } dt { font-weight:600; margin-top:8px; } dd { margin:0; color:#4b5563; font-size:14px; }
  ul.plain { margin:4px 0; padding-left:20px; font-size:14px; } ul.plain li { margin-bottom:5px; }
</style>
</head>
<body>
<header>
  <h1>Car Dealer Sales - Prescriptive Analysis</h1>
  <p id="sub"></p>
  <nav><a href="#recs">Recommendations</a><a href="#assumptions">Assumptions</a><a href="#discount">Discount policy</a><a href="#approval">Deal approval</a>
       <a href="#stock">Stock mix</a><a href="#policies">Policy comparison</a><a href="#targets">Targets</a><a href="#tornado">Sensitivity</a><a href="#notes">How to read this</a></nav>
</header>
<main>
  <section id="recs">
    <h2>Recommendations</h2>
    <p class="note">Generated from the analysis below and updated whenever you change an assumption. Each one says how confident it is and what would change it.</p>
    <div class="recs" id="rec-list"></div>
  </section>

  <section id="assumptions">
    <h2>Assumptions (shared by every tool)</h2>
    <div class="card">
      <p class="note">These cannot be measured from the data, because it only holds deals that closed. Set them to what the business believes;
        the sensitivity section shows which ones matter most.</p>
      <div class="assume">
        <div><label>Customer response: <span id="as-k-out"></span></label><input type="range" id="as-k" min="0" max="30" step="0.5">
          <small>Share of affected deals lost for each percentage point of discount taken away.</small></div>
        <div><label>Cost of a manager review</label><input type="number" id="as-cost" min="0" step="10">
          <small>Manager time plus delay, in dollars, per reviewed deal.</small></div>
        <div><label>Review success rate: <span id="as-succ-out"></span></label><input type="range" id="as-succ" min="0" max="100" step="5">
          <small>Share of reviewed low-margin deals the manager brings back up to the margin line.</small></div>
        <div><label>Deals lost to review delay: <span id="as-delay-out"></span></label><input type="range" id="as-delay" min="0" max="15" step="0.5">
          <small>Share of reviewed deals where the customer walks away while waiting.</small></div>
        <div><label>Low-margin line</label><select id="as-line"></select>
          <small>A deal below this margin counts as low margin.</small></div>
        <div><label>&nbsp;</label><button class="btn" id="as-reset" type="button">Reset to defaults</button></div>
      </div>
    </div>
  </section>

  <section id="discount">
    <h2>1. Discount-policy optimiser</h2>
    <div class="card">
      <p class="note">If discounts above a cap are cut back to the cap, profit on deals that still close goes up, but some customers walk away.
        For every possible cap the tool adds up the expected result over the past deals and finds the cap with the highest expected profit.</p>
      <div class="controls"><label>Set caps <select id="dp-seg"></select></label></div>
      <div id="dp-kpis" class="kpis"></div>
      <div id="dp-chart" class="chart"></div>
      <div id="dp-table"></div>
      <div id="dp-text" class="callout"></div>
    </div>
  </section>

  <section id="approval">
    <h2>2. Deal-approval threshold</h2>
    <div class="card">
      <p class="note">Every deal gets a low-margin risk score from the predictive model. Deals at or above a threshold go to a manager for review.
        A review costs time and can lose a deal; when it works it lifts a low-margin deal back to the margin line. The tool finds the threshold
        with the highest net benefit. Risk scores are out-of-sample (each deal scored by a model that never saw it).</p>
      <div class="controls">
        <label>Threshold <input type="range" id="ap-t" min="0" max="1" step="0.01"> <b id="ap-t-out"></b></label>
        <button class="btn" id="ap-best" type="button">Set to best</button>
      </div>
      <div id="ap-kpis" class="kpis"></div>
      <div id="ap-chart" class="chart"></div>
      <div id="ap-text" class="callout"></div>
    </div>
  </section>

  <section id="stock">
    <h2>3. Stock-mix optimiser</h2>
    <div class="card">
      <p class="note">How many cars of each make and type should the dealership buy for the coming months? The optimiser picks whole numbers of cars that
        maximise expected gross profit, without buying more than expected demand and without going over the budget. Demand, cost and profit per car
        come from past sales.</p>
      <div class="controls">
        <label>Planning period <select id="st-months"></select></label>
        <label>Stock budget <input type="range" id="st-budget" step="5000"> <b id="st-budget-out"></b></label>
        <label>Demand vs past pace <input type="range" id="st-mult" min="0.5" max="1.5" step="0.1"> <b id="st-mult-out"></b></label>
        <label>Max budget per make <select id="st-share"></select></label>
      </div>
      <div id="st-kpis" class="kpis"></div>
      <h4>Recommended stock</h4><div id="st-table"></div>
      <h4 style="margin-top:14px">Expected profit for every budget</h4>
      <p class="note">Where the curve flattens, extra budget buys little: demand, not money, is the limit.</p><div id="st-chart" class="chart"></div>
      <div id="st-text" class="callout"></div>
    </div>
  </section>

  <section id="policies">
    <h2>4. Policy comparison: next 3 months, simulated</h2>
    <div class="card">
      <p class="note">Each simulated quarter draws a number of deals per month and the deals themselves from past sales, then plays out every policy on
        the same deals (so differences come from the policy, not luck). Customer reactions and review outcomes follow the shared assumptions.</p>
      <div class="controls"><label>Simulations <select id="ps-n"></select></label><button class="btn" id="ps-run" type="button">Run again</button></div>
      <div id="ps-chart" class="chart"></div>
      <div id="ps-table"></div>
      <div id="ps-text" class="callout"></div>
    </div>
  </section>

  <section id="targets">
    <h2>5. Target setting for <span class="tq"></span></h2>
    <div class="card">
      <p class="note" id="tg-note"></p>
      <div class="controls">
        <label>Chance each person should have of hitting their target <input type="range" id="tg-conf" min="50" max="90" step="5" value="70"> <b id="tg-conf-out"></b></label>
        <label>Team goal for <span class="tq"></span> <input type="number" id="tg-goal" step="10000" min="0"></label>
        <select id="tg-n"></select>
      </div>
      <div id="tg-kpis" class="kpis"></div>
      <div id="tg-chart" class="chart"></div>
      <div id="tg-table"></div>
      <div id="tg-text" class="callout"></div>
    </div>
  </section>

  <section id="tornado">
    <h2>6. Sensitivity: which assumptions matter most?</h2>
    <div class="card">
      <p class="note">Each bar moves one assumption to a low and a high value while holding the others at their current settings, and shows the effect on
        the yearly gain of the recommended policy. Long bars matter most. A bar that crosses zero means that assumption alone can flip the decision.</p>
      <div class="controls"><label>Decision <select id="tn-dec"></select></label></div>
      <div id="tn-chart" class="chart"></div>
      <div id="tn-text" class="callout"></div>
    </div>
  </section>

  <section id="notes">
    <h2>How to read this report</h2>
    <div class="grid">
      <div class="card"><h4>Data to collect next</h4>
        <p class="note">These would replace the biggest assumptions with measurements.</p>
        <ul class="plain">
          <li><b>Lost quotes:</b> every quote given, its discount, and whether the customer bought. This measures customer response directly, the assumption the discount decision depends on most.</li>
          <li><b>Days in stock and holding cost per car:</b> needed to optimise stock properly, including the cost of cars that do not sell.</li>
          <li><b>Manager review log:</b> which deals were reviewed, how long it took and the outcome. This measures review success and delay losses.</li>
          <li><b>Leads and test drives per salesperson:</b> separates skill from opportunity when setting targets.</li>
          <li><b>At least two full years of sales:</b> needed to see seasonality.</li>
        </ul></div>
      <div class="card"><h4>Glossary</h4><dl>
        <dt>Prescriptive analysis</dt><dd>Comparing possible actions and recommending the one that best meets a goal, given the constraints and the assumptions.</dd>
        <dt>Expected value</dt><dd>The average result over all the ways things could turn out, weighted by how likely each one is.</dd>
        <dt>Optimisation</dt><dd>Searching all allowed choices for the best one. The stock tool uses integer programming (whole cars only); the Python script checks it with scipy's MILP solver.</dd>
        <dt>Constraint</dt><dd>A limit the answer must respect, such as the budget or expected demand.</dd>
        <dt>Shadow price / marginal value</dt><dd>How much the goal improves if a constraint is relaxed a little, for example profit from an extra $10,000 of budget.</dd>
        <dt>Decision threshold</dt><dd>The risk level at which an action (a review) is triggered, chosen by weighing the cost of acting against the cost of not acting.</dd>
        <dt>Common random numbers</dt><dd>Running every policy on the same simulated deals so that differences come from the policies, not from luck.</dd>
        <dt>Tornado chart / break-even value</dt><dd>Sensitivity analysis: how much each assumption moves the result, and the value at which a decision stops paying off.</dd>
        <dt>Limits</dt><dd>Sixty fictional closed deals. Customer response, review effects and holding costs are assumptions, so treat recommendations as a demonstration of the method.</dd>
      </dl></div>
    </div>
  </section>
</main>
<div id="tip"></div>

<script>
"use strict";
const DATA = __RECORDS_JSON__;
const P = __PAYLOAD_JSON__;
const META = P.meta, DEF = META.defaults, N = DATA.length;
const PALETTE = ["#2563eb","#f97316","#10b981","#a855f7","#ef4444","#06b6d4","#eab308","#ec4899"];

/* ------------------------------------------------------------------ helpers */
const $ = id => document.getElementById(id);
const val = id => $(id).value;
const esc = s => String(s).replace(/[&<>"']/g, c => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
const sum = a => { let s = 0; for (const v of a) s += v; return s; };
const mean = a => a.length ? sum(a) / a.length : NaN;
const minOf = a => { let m = Infinity; for (const v of a) if (v < m) m = v; return m; };
const maxOf = a => { let m = -Infinity; for (const v of a) if (v > m) m = v; return m; };
const fmtN = (v, d) => Number.isFinite(v) ? v.toLocaleString("en-US", {minimumFractionDigits: d, maximumFractionDigits: d}) : "-";
const fmtMoney = v => Number.isFinite(v) ? (v < -0.5 ? "-" : "") + "$" + Math.round(Math.abs(v)).toLocaleString("en-US") : "-";
const fmtSMoney = v => Number.isFinite(v) ? (v < -0.5 ? "-" : "+") + "$" + Math.round(Math.abs(v)).toLocaleString("en-US") : "-";
const fmtMoneyShort = v => { if (!Number.isFinite(v)) return "-"; const a = Math.abs(v), s = v < 0 ? "-" : "";
  if (a >= 1e6) return s + "$" + (a / 1e6).toFixed(2) + "M"; if (a >= 1e4) return s + "$" + Math.round(a / 1e3) + "K"; if (a >= 1e3) return s + "$" + (a / 1e3).toFixed(1) + "K"; return s + "$" + Math.round(a); };
const fmtPct0 = v => Number.isFinite(v) ? Math.round(v * 100) + "%" : "-";
function fillSelect(id, opts, def) { const s = $(id); s.innerHTML = opts.map(o => '<option value="' + esc(o[0]) + '">' + esc(o[1]) + "</option>").join(""); if (def !== undefined) s.value = def; }
function safe(name, fn) { try { fn(); } catch (e) { console.error(name, e); const el = document.createElement("p"); el.className = "note"; el.textContent = "Could not draw " + name + ": " + e.message; document.querySelector("main").appendChild(el); } }
function tbl(headers, rows, keyFirst) { const cell = c => (c && typeof c === "object" && "html" in c) ? c.html : esc(c);
  return '<div class="table-wrap"><table><thead><tr>' + headers.map(h => "<th>" + esc(h) + "</th>").join("") + "</tr></thead><tbody>" +
    rows.map(r => "<tr" + (keyFirst && keyFirst.has(r[0]) ? ' class="key"' : "") + ">" + r.map(c => "<td>" + cell(c) + "</td>").join("") + "</tr>").join("") + "</tbody></table></div>"; }
const kpiHTML = items => items.map(k => '<div class="kpi' + (k[3] ? " hl" : "") + '"><span>' + k[0] + "</span><b>" + k[1] + "</b><small>" + (k[2] || "") + "</small></div>").join("");
const badge = (text, kind) => ({html: '<span class="badge ' + kind + '">' + esc(text) + "</span>"});
function rng(seed) { let a = seed >>> 0; return () => { a = (a + 0x6D2B79F5) | 0; let t = Math.imul(a ^ (a >>> 15), 1 | a); t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t; return ((t ^ (t >>> 14)) >>> 0) / 4294967296; }; }
function poisson(lam, r) { if (lam <= 0) return 0; if (lam > 30) { let k = 0; for (let i = 0; i < 4; i++) k += poisson(lam / 4, r); return k; } const L = Math.exp(-lam); let k = 0, p = 1; do { k++; p *= r(); } while (p > L); return k - 1; }
function q(sorted, p) { const n = sorted.length; if (!n) return NaN; const h = (n - 1) * p, lo = Math.floor(h), hi = Math.ceil(h); return sorted[lo] + (h - lo) * (sorted[hi] - sorted[lo]); }

/* tooltip + svg */
const tip = $("tip");
function moveTip(ev) { const pad = 14; let x = ev.clientX + pad, y = ev.clientY + pad; const w = tip.offsetWidth, h = tip.offsetHeight;
  if (x + w > innerWidth - 8) x = ev.clientX - w - pad; if (y + h > innerHeight - 8) y = ev.clientY - h - pad; tip.style.left = Math.max(4, x) + "px"; tip.style.top = Math.max(4, y) + "px"; }
function hover(node, htmlFn) { node.addEventListener("mouseenter", e => { tip.innerHTML = htmlFn(); tip.style.display = "block"; moveTip(e); });
  node.addEventListener("mousemove", moveTip); node.addEventListener("mouseleave", () => { tip.style.display = "none"; }); }
const NS = "http://www.w3.org/2000/svg";
function S(tag, attrs, parent) { const e = document.createElementNS(NS, tag); for (const k in attrs) if (attrs[k] != null) e.setAttribute(k, attrs[k]); if (parent) parent.appendChild(e); return e; }
function T(parent, x, y, text, attrs) { const t = S("text", Object.assign({x:x, y:y}, attrs || {}), parent); t.textContent = text; return t; }
function canvas(id, height) { tip.style.display = "none"; const box = $(id); box.innerHTML = ""; const W = Math.max(320, box.clientWidth || 600), H = height || 340;
  return {box:box, svg:S("svg", {width:W, height:H, viewBox:"0 0 " + W + " " + H}, box), W:W, H:H}; }
const lin = (d0, d1, r0, r1) => v => d1 === d0 ? (r0 + r1) / 2 : r0 + (v - d0) / (d1 - d0) * (r1 - r0);
function niceTicks(min, max, count) { count = count || 5;
  if (min === max) { if (min === 0) max = 1; else { const d = Math.abs(min) * 0.1; min -= d; max += d; } }
  const raw = (max - min) / count, mag = Math.pow(10, Math.floor(Math.log10(raw))), norm = raw / mag, step = (norm < 1.5 ? 1 : norm < 3 ? 2 : norm < 7 ? 5 : 10) * mag;
  const lo = Math.floor(min / step + 1e-9) * step, hi = Math.ceil(max / step - 1e-9) * step, ticks = [];
  for (let i = 0; ; i++) { const v = lo + i * step; if (v > hi + step * 1e-9) break; ticks.push(+v.toFixed(10)); } return {ticks, lo, hi}; }
const GRID = "#e5e7eb", AXIS = "#9ca3af", TXT = "#6b7280";
function yAxis(c, m, sc, ticks, fmt, label) { ticks.forEach(t => { S("line", {x1:m.l, x2:c.W - m.r, y1:sc(t), y2:sc(t), stroke:GRID}, c.svg);
  T(c.svg, m.l - 8, sc(t) + 4, fmt(t), {"text-anchor":"end", "font-size":11, fill:TXT}); });
  if (label) { const cy = (m.t + c.H - m.b) / 2; T(c.svg, 13, cy, label, {transform:"rotate(-90 13 " + cy + ")", "text-anchor":"middle", "font-size":11, fill:TXT}); } }
function xTicks(c, m, sc, ticks, fmt, label) { ticks.forEach(t => T(c.svg, sc(t), c.H - m.b + 16, fmt(t), {"text-anchor":"middle", "font-size":11, fill:TXT}));
  if (label) T(c.svg, (m.l + c.W - m.r) / 2, c.H - 8, label, {"text-anchor":"middle", "font-size":11, fill:TXT}); }
function legend(c, items, x, y) { let cx = x; items.forEach(it => {
  if (it.line) S("line", {x1:cx, x2:cx + 14, y1:y - 4, y2:y - 4, stroke:it.color, "stroke-width":2.5, "stroke-dasharray":it.dash || null}, c.svg);
  else S("rect", {x:cx, y:y - 10, width:13, height:11, fill:it.color, "fill-opacity":it.op || 1, rx:2}, c.svg);
  T(c.svg, cx + 18, y, it.label, {"font-size":11.5, fill:"#374151"}); cx += 18 + it.label.length * 6.3 + 14; }); }

/* ------------------------------------------------------------------ shared assumptions */
const A = () => ({k:+val("as-k") / 100, cost:+val("as-cost"), succ:+val("as-succ") / 100, delay:+val("as-delay") / 100, line:val("as-line")});
const ANN = META.annual;
function setDefaults() { $("as-k").value = DEF.k; $("as-cost").value = DEF.reviewCost; $("as-succ").value = DEF.success; $("as-delay").value = DEF.delayLoss; $("as-line").value = DEF.line; }
function showAssumptions() { const a = A();
  $("as-k-out").textContent = fmtN(a.k * 100, 1) + "% per point";
  $("as-succ-out").textContent = fmtPct0(a.succ); $("as-delay-out").textContent = fmtN(a.delay * 100, 1) + "%"; }

/* ------------------------------------------------------------------ 1. discount policy */
const CAPS = []; for (let i = Math.round(META.capMax * 10); i >= 0; i--) CAPS.push(i / 10);   // high to low: ties keep the higher cap
function capEval(rows, cap, k, sD, sL) { sD = sD || 1; sL = sL || 1; let gain = 0, aff = 0, lost = 0, extra = 0;
  for (const r of rows) { const d = r.discPct * sD, L = r.list * sL, Pf = L * (1 - d / 100) - r.cost * sL, delta = d - cap;
    if (delta > 1e-9) { const pl = Math.min(1, k * delta); gain += (1 - pl) * (Pf + delta / 100 * L) - Pf; aff++; lost += pl; extra += (1 - pl) * delta / 100 * L; } }
  return {gain, aff, lost, extra}; }
function bestCap(rows, k, sD, sL) { let best = {cap:null, gain:0, aff:0, lost:0};
  for (const c of CAPS) { const e = capEval(rows, c, k, sD, sL); if (e.gain > best.gain + 1e-6) best = Object.assign({cap:c}, e); } return best; }
function capSegments() { const seg = val("dp-seg");
  if (seg === "all") return [{name:"All deals", rows:DATA}];
  return [...new Set(DATA.map(r => r[seg]))].sort().map(v => ({name:v, rows:DATA.filter(r => r[seg] === v)})); }
function breakEvenK(rows, cap) { if (cap === null) return null; let lo = 0, hi = 1; if (capEval(rows, cap, 0).gain <= 0) return 0;
  for (let i = 0; i < 60; i++) { const mid = (lo + hi) / 2; if (capEval(rows, cap, mid).gain > 0) lo = mid; else hi = mid; } return (lo + hi) / 2; }
let CAPREC = null;
function renderDiscount() {
  const a = A(), segs = capSegments(), res = segs.map(s => Object.assign({name:s.name, rows:s.rows}, bestCap(s.rows, a.k)));
  const overall = bestCap(DATA, a.k), totGain = sum(res.map(r => r.gain));
  CAPREC = {overall, segments:res, seg:val("dp-seg"), gainYr:totGain * ANN, beK:breakEvenK(DATA, overall.cap)};
  const profitNow = sum(DATA.map(r => r.profit));
  $("dp-kpis").innerHTML = kpiHTML([
    ["Recommended cap", val("dp-seg") === "all" ? (overall.cap === null ? "No cap" : fmtN(overall.cap, 1) + "%") : res.length + " caps", val("dp-seg") === "all" ? "one cap for every deal" : "see table", true],
    ["Expected extra profit", fmtSMoney(totGain * ANN) + " / yr", fmtSMoney(totGain) + " over the " + META.ytdDays + " days of data (" + fmtN(totGain / profitNow * 100, 1) + "%)"],
    ["Deals affected", sum(res.map(r => r.aff)) + " of " + N, "had a discount above their cap"],
    ["Deals expected to be lost", fmtN(sum(res.map(r => r.lost)), 1), "customers who walk away instead"]]);
  // chart: expected gain per year vs cap, one line per segment
  const c = canvas("dp-chart", 330), m = {l:72, r:16, t:26, b:46}, curves = segs.map(s => CAPS.map(cp => ({cap:cp, g:capEval(s.rows, cp, a.k).gain * ANN})));
  const all = [0]; curves.forEach(cv => cv.forEach(p => all.push(p.g)));
  const xt = niceTicks(0, META.capMax, 6), yt = niceTicks(minOf(all), maxOf(all), 6), x = lin(xt.lo, xt.hi, m.l, c.W - m.r), y = lin(yt.lo, yt.hi, c.H - m.b, m.t);
  yAxis(c, m, y, yt.ticks, fmtMoneyShort, "Extra profit per year");
  xTicks(c, m, x, xt.ticks, v => fmtN(v, 0) + "%", "Discount cap (% of list price); right edge = no cap");
  S("line", {x1:m.l, x2:c.W - m.r, y1:y(0), y2:y(0), stroke:"#111827"}, c.svg);
  curves.forEach((cv, i) => { const col = PALETTE[i % PALETTE.length];
    S("path", {d:"M" + cv.map(p => x(p.cap) + "," + y(p.g)).join(" L"), fill:"none", stroke:col, "stroke-width":2.2}, c.svg);
    const b = res[i]; if (b.cap !== null) { const dot = S("circle", {cx:x(b.cap), cy:y(b.gain * ANN), r:6, fill:col, stroke:"#fff", "stroke-width":2}, c.svg);
      hover(dot, () => "<b>" + esc(b.name) + ": best cap " + fmtN(b.cap, 1) + "%</b><br>Expected extra profit " + fmtSMoney(b.gain * ANN) + " a year<br>" + b.aff + " deals affected, about " + fmtN(b.lost, 1) + " lost"); }
    for (let j = 0; j < cv.length; j += 3) { const p = cv[j], h = S("circle", {cx:x(p.cap), cy:y(p.g), r:7, fill:"transparent"}, c.svg);
      hover(h, () => "<b>" + esc(segs[i].name) + ": cap at " + fmtN(p.cap, 1) + "%</b><br>Expected change " + fmtSMoney(p.g) + " a year"); } });
  if (segs.length > 1) legend(c, segs.map((s, i) => ({label:s.name, color:PALETTE[i % PALETTE.length], line:true})), m.l, 14);
  $("dp-table").innerHTML = tbl(["Segment", "Deals", "Best cap", "Deals affected", "Expected lost", "Extra profit / yr", "Break-even customer response"],
    res.map(r => { const be = breakEvenK(r.rows, r.cap); return [r.name, r.rows.length, r.cap === null ? "No cap" : fmtN(r.cap, 1) + "%", r.aff, fmtN(r.lost, 1), fmtSMoney(r.gain * ANN),
      be === null ? "-" : fmtN(be * 100, 1) + "% per point"]; }));
  const be = CAPREC.beK;
  $("dp-text").innerHTML = overall.cap === null
    ? "With customers this sensitive (" + fmtN(a.k * 100, 1) + "% of deals lost per point of discount removed), <b>no cap</b> is best: every cap loses more profit through walk-aways than it gains on the deals that stay."
    : "Capping discounts at <b>" + fmtN(overall.cap, 1) + "%</b> is expected to add about <b>" + fmtSMoney(overall.gain * ANN) + " a year</b>, but only if customers react as assumed. " +
      "It stops paying off if more than <b>" + fmtN(be * 100, 1) + "% of affected deals are lost per point of discount removed</b>. The current assumption is " + fmtN(a.k * 100, 1) + "%." +
      (overall.gain * ANN < 0.01 * sum(DATA.map(r => r.profit)) * ANN ? " The gain is under 1% of profit, so the decision is close to neutral." : "") +
      (val("dp-seg") !== "all" ? "<br>Separate caps per segment add up to " + fmtSMoney(totGain * ANN) + " a year vs " + fmtSMoney(overall.gain * ANN) + " for one cap, but are based on fewer deals each." : "");
}

/* ------------------------------------------------------------------ 2. approval threshold */
const AP = () => P.approval[val("as-line")];
function apEval(t, a, o) { o = o || {}; const ap = AP(), cost = a.cost * (o.sCost || 1), succ = Math.min(1, a.succ), delay = Math.min(1, a.delay), sVal = o.sVal || 1;
  let net = 0, flag = 0, caught = 0;
  for (let i = 0; i < N; i++) { if (ap.p[i] >= t - 1e-12) { flag++; const P0 = DATA[i].profit; if (ap.low[i]) caught++;
    net += (1 - delay) * (P0 + (ap.low[i] ? succ * ap.short[i] * sVal : 0)) - P0 - cost; } }
  return {net, flag, caught}; }
function bestT(a, o) { let best = {t:null, net:0, flag:0, caught:0}; for (let j = 100; j >= 0; j--) { const e = apEval(j / 100, a, o); if (e.net > best.net + 1e-6) best = Object.assign({t:j / 100}, e); } return best; }
let APREC = null;
function renderApproval(fromSlider) {
  const a = A(), ap = AP(), best = bestT(a);
  APREC = {best, netYr:best.net * ANN, auc:ap.auc, line:ap.line};
  if (!fromSlider) $("ap-t").value = best.t === null ? 1 : best.t;
  const t = +val("ap-t"), e = apEval(t, a), fa = e.flag - e.caught, missed = ap.nLow - e.caught;
  $("ap-t-out").textContent = "risk " + fmtPct0(t) + " or more" + (best.t !== null && Math.abs(t - best.t) < 1e-9 ? " (best)" : "");
  $("ap-kpis").innerHTML = kpiHTML([
    ["Best threshold", best.t === null ? "Review nothing" : "Risk " + fmtPct0(best.t) + "+", best.t === null ? "no threshold has a positive net benefit" : "net " + fmtSMoney(best.net * ANN) + " a year", true],
    ["Deals reviewed (this threshold)", e.flag + " of " + N, fmtN(e.flag / META.ytdDays * 30.4, 1) + " a month"],
    ["Low-margin deals caught", e.caught + " of " + ap.nLow, missed + " missed, " + fa + " false alarms"],
    ["Net benefit (this threshold)", fmtSMoney(e.net * ANN) + " / yr", fmtSMoney(e.net) + " over the data period"]]);
  const c = canvas("ap-chart", 320), m = {l:72, r:16, t:22, b:46}, pts = []; for (let j = 0; j <= 100; j++) pts.push({t:j / 100, v:apEval(j / 100, a).net * ANN});
  const yt = niceTicks(Math.min(0, minOf(pts.map(p => p.v))), Math.max(0, maxOf(pts.map(p => p.v))), 6), x = lin(0, 1, m.l, c.W - m.r), y = lin(yt.lo, yt.hi, c.H - m.b, m.t);
  yAxis(c, m, y, yt.ticks, fmtMoneyShort, "Net benefit per year");
  xTicks(c, m, x, [0, 0.2, 0.4, 0.6, 0.8, 1], fmtPct0, "Review deals whose low-margin risk is at or above this threshold");
  S("line", {x1:m.l, x2:c.W - m.r, y1:y(0), y2:y(0), stroke:"#111827"}, c.svg);
  S("path", {d:"M" + pts.map(p => x(p.t) + "," + y(p.v)).join(" L"), fill:"none", stroke:PALETTE[0], "stroke-width":2.2}, c.svg);
  for (let j = 0; j <= 100; j += 2) { const p = pts[j], h = S("circle", {cx:x(p.t), cy:y(p.v), r:6, fill:"transparent"}, c.svg); hover(h, () => { const q2 = apEval(p.t, a);
    return "<b>Threshold " + fmtPct0(p.t) + "</b><br>Review " + q2.flag + " deals, catch " + q2.caught + " of " + ap.nLow + " low-margin deals<br>Net benefit " + fmtSMoney(p.v) + " a year"; }); }
  S("line", {x1:x(t), x2:x(t), y1:m.t, y2:c.H - m.b, stroke:PALETTE[1], "stroke-dasharray":"5 4", "stroke-width":1.5}, c.svg);
  if (best.t !== null) S("circle", {cx:x(best.t), cy:y(best.net * ANN), r:6, fill:PALETTE[2], stroke:"#fff", "stroke-width":2}, c.svg);
  legend(c, [{label:"Net benefit", color:PALETTE[0], line:true}, {label:"Selected threshold", color:PALETTE[1], line:true, dash:"5 4"}, {label:"Best", color:PALETTE[2]}], m.l, 12);
  $("ap-text").innerHTML = (best.t === null
    ? "With these assumptions <b>no review policy pays off</b>: the cost of reviews and lost deals is higher than the margin recovered."
    : "Review deals with a low-margin risk of <b>" + fmtPct0(best.t) + " or more</b>. That means about " + fmtN(best.flag / META.ytdDays * 30.4, 1) + " reviews a month, catching " + best.caught + " of " + ap.nLow +
      " low-margin deals, for an expected net gain of <b>" + fmtSMoney(best.net * ANN) + " a year</b>." +
      (() => { const ok = pts.filter(p => p.v >= 0.8 * best.net * ANN); return " The curve is jagged because it rests on " + N + " deals: any threshold from " + fmtPct0(minOf(ok.map(p => p.t))) +
        " to " + fmtPct0(maxOf(ok.map(p => p.t))) + " gets at least 80% of the best result" + (ok.length < pts.length && ok.some((p, i) => i && ok[i - 1] && Math.abs(p.t - ok[i - 1].t) > 0.011) ? " (not every threshold in between does)" : "") + "."; })()) +
    "<br>The risk model's AUC for a " + ap.line + "% line is " + fmtN(ap.auc, 2) + (ap.auc < 0.7 ? ": <b>weak</b>, so reviews are close to random and the policy relies on reviewing many deals." : ": usable.") +
    (ap.nLow > N / 2 ? "<br><b>Caution:</b> at this line " + ap.nLow + " of " + N + " past deals count as low margin. The result assumes a manager can lift ordinary deals to " + ap.line + "%, which is optimistic." : "");
}

/* ------------------------------------------------------------------ 3. stock mix */
function stockItems() { const months = +val("st-months"), days = META.horizonDays[months], mult = +val("st-mult");
  return P.stock.map(s => Object.assign({}, s, {demand:s.rate * days * mult, U:Math.floor(s.rate * days * mult + 0.5)})); }
function solveStock(items, B, share) {
  /* Exact integer optimisation. For each make, list every allowed combination of new and used cars, then combine makes one at a time,
     keeping only "efficient" plans (no other plan costs less and earns more). The best plan within the budget is the last one kept. */
  const makes = [...new Set(items.map(i => i.make))].sort();
  let front = [{cost:0, pr:0, x:new Array(items.length).fill(0)}];
  for (const mk of makes) {
    const idx = items.map((it, i) => i).filter(i => items[i].make === mk), combos = [];
    const rec = (j, x, cost, pr) => { if (j === idx.length) { if (cost <= B + 1e-6 && (!share || cost <= share * B + 1e-6)) combos.push({x:x.slice(), cost, pr}); return; }
      const it = items[idx[j]]; for (let u = 0; u <= it.U; u++) { x.push(u); rec(j + 1, x, cost + u * it.cost, pr + u * it.profit); x.pop(); } };
    rec(0, [], 0, 0);
    const cand = [];
    for (const f of front) for (const cb of combos) { const cost = f.cost + cb.cost; if (cost <= B + 1e-6) cand.push({cost, pr:f.pr + cb.pr, f, cb}); }
    cand.sort((a, b) => a.cost - b.cost || b.pr - a.pr);
    const next = []; let bestPr = -Infinity;
    for (const c of cand) if (c.pr > bestPr + 1e-9) { bestPr = c.pr; const x = c.f.x.slice(); idx.forEach((i, j) => x[i] = c.cb.x[j]); next.push({cost:c.cost, pr:c.pr, x}); }
    front = next;
  }
  const best = front[front.length - 1];
  return {x:best.x, profit:best.pr, cost:best.cost};
}
function stockBudgetRange() { const items = stockItems(), full = sum(items.map(i => i.U * i.cost)), mx = Math.max(50000, Math.ceil(full / 50000) * 50000), el = $("st-budget");
  el.min = 0; el.max = mx; if (+el.value > mx) el.value = mx; }
let STREC = null;
function renderStock() {
  const items = stockItems(), B = +val("st-budget"), share = +val("st-share"), sol = solveStock(items, B, share), more = solveStock(items, B + 10000, share);
  const months = +val("st-months"), full = sum(items.map(i => i.U * i.cost)), cars = sum(sol.x);
  $("st-budget-out").textContent = fmtMoney(B); $("st-mult-out").textContent = fmtN(+val("st-mult") * 100, 0) + "%";
  STREC = {sol, items, B, months, marginal:more.profit - sol.profit, full};
  $("st-kpis").innerHTML = kpiHTML([["Cars to buy", String(cars), "expected demand " + fmtN(sum(items.map(i => i.demand)), 1) + " cars in " + months + " months", true],
    ["Expected gross profit", fmtMoney(sol.profit), "if they all sell at the average past profit"],
    ["Budget used", fmtMoney(sol.cost) + " of " + fmtMoney(B), fmtPct0(B ? sol.cost / B : 0) + " used"],
    ["Profit from the next $10,000", fmtSMoney(more.profit - sol.profit), "marginal value of more budget"]]);
  $("st-table").innerHTML = tbl(["Make / type", "Past sales", "Avg cost", "Avg profit", "Profit per $1,000", "Expected demand", "Buy", "Capital"],
    items.map((it, i) => [it.make + " " + it.type.toLowerCase(), it.n, fmtMoney(it.cost), fmtMoney(it.profit), fmtMoney(it.profit / it.cost * 1000), fmtN(it.demand, 1) + " (max " + it.U + ")",
      sol.x[i] ? {html:"<b>" + sol.x[i] + "</b>"} : "0", fmtMoney(sol.x[i] * it.cost)]).sort((a, b) => parseFloat(String(b[4]).replace(/[$,]/g, "")) - parseFloat(String(a[4]).replace(/[$,]/g, "")))) +
    '<p class="note">Sorted by profit per $1,000 of stock. "Max" is the expected demand rounded to whole cars: the optimiser never buys more than that.</p>';
  // frontier
  const c = canvas("st-chart", 300), m = {l:68, r:16, t:16, b:46}, mx = +$("st-budget").max, pts = [];
  for (let i = 0; i <= 30; i++) { const b = mx * i / 30; pts.push({b, p:solveStock(items, b, share).profit}); }
  const x = lin(0, mx, m.l, c.W - m.r), yt = niceTicks(0, Math.max(1, maxOf(pts.map(p => p.p))), 5), y = lin(yt.lo, yt.hi, c.H - m.b, m.t);
  yAxis(c, m, y, yt.ticks, fmtMoneyShort, "Expected profit"); xTicks(c, m, x, niceTicks(0, mx, 5).ticks.filter(t => t <= mx), fmtMoneyShort, "Stock budget");
  S("path", {d:"M" + pts.map(p => x(p.b) + "," + y(p.p)).join(" L"), fill:"none", stroke:PALETTE[0], "stroke-width":2.2}, c.svg);
  pts.forEach(p => { const h = S("circle", {cx:x(p.b), cy:y(p.p), r:6, fill:"transparent"}, c.svg); hover(h, () => "<b>Budget " + fmtMoney(p.b) + "</b><br>Expected profit about " + fmtMoney(p.p)); });
  S("line", {x1:x(Math.min(B, mx)), x2:x(Math.min(B, mx)), y1:m.t, y2:c.H - m.b, stroke:PALETTE[1], "stroke-dasharray":"5 4", "stroke-width":1.5}, c.svg);
  S("circle", {cx:x(Math.min(B, mx)), cy:y(sol.profit), r:6, fill:PALETTE[1], stroke:"#fff", "stroke-width":2}, c.svg);
  const top = items.map((it, i) => ({it, u:sol.x[i]})).filter(o => o.u > 0).sort((a, b) => b.u - a.u).slice(0, 3);
  $("st-text").innerHTML = (cars ? "Buy <b>" + cars + " cars</b> for " + fmtMoney(sol.cost) + ", led by " + top.map(o => o.u + " " + esc(o.it.make) + " " + o.it.type.toLowerCase()).join(", ") +
    ", for an expected gross profit of <b>" + fmtMoney(sol.profit) + "</b>." : "The budget is too small to buy any car.") +
    (more.profit - sol.profit < 1 ? " Extra budget would add nothing: expected demand is the limit, not money." : " Another $10,000 of budget would add about " + fmtMoney(more.profit - sol.profit) + " of expected profit.") +
    "<br>The plan assumes every car sells within " + months + " months at its segment's average past profit, and ignores holding costs. Segments with few past sales have uncertain demand.";
}

/* ------------------------------------------------------------------ 4. policy comparison */
let psSeed = 2024;
function policies() { const list = [{name:"Current way of working", kind:"none"}], rc = CAPREC.overall.cap, ap = APREC.best;
  [3, 4, 5].forEach(cp => list.push({name:"Cap discounts at " + cp + "%", kind:"cap", cap:cp}));
  if (rc !== null && ![3, 4, 5].includes(rc)) list.push({name:"Recommended cap (" + fmtN(rc, 1) + "%)", kind:"cap", cap:rc, rec:true});
  else if (rc !== null) list.find(p => p.cap === rc).rec = true;
  if (ap.t !== null) list.push({name:"Manager review (risk " + fmtPct0(ap.t) + "+)", kind:"review", t:ap.t, rec:true});
  return list; }
let PSREC = null;
function runPolicies() {
  const a = A(), pol = policies(), nSim = +val("ps-n"), r = rng(psSeed), units = META.monthUnits, ap = AP(), res = pol.map(() => new Float64Array(nSim));
  for (let s = 0; s < nSim; s++) for (let mth = 0; mth < 3; mth++) { const k = units[Math.floor(r() * units.length)];
    for (let j = 0; j < k; j++) { const i = Math.floor(r() * N), row = DATA[i], u1 = r(), u2 = r(), u3 = r();
      pol.forEach((p, pi) => { let v = row.profit;
        if (p.kind === "cap") { const delta = row.discPct - p.cap; if (delta > 1e-9) v = u1 < Math.min(1, a.k * delta) ? 0 : row.profit + delta / 100 * row.list; }
        else if (p.kind === "review" && ap.p[i] >= p.t - 1e-12) v = (u2 < a.delay ? 0 : row.profit + (ap.low[i] && u3 < a.succ ? ap.short[i] : 0)) - a.cost;
        res[pi][s] += v; }); } }
  const base = res[0], stats = pol.map((p, pi) => { const so = Array.from(res[pi]).sort((x, y) => x - y), diff = Array.from(res[pi]).map((v, s) => v - base[s]);
    return Object.assign({}, p, {mean:mean(so), p10:q(so, 0.1), p50:q(so, 0.5), p90:q(so, 0.9), gain:mean(diff), better:diff.filter(d => d > 1e-9).length / nSim, worse:diff.filter(d => d < -1e-9).length / nSim}); });
  PSREC = stats;
  const c = canvas("ps-chart", 70 + stats.length * 42), m = {l:220, r:24, t:18, b:44}, all = []; stats.forEach(s => all.push(s.p10, s.p90));
  const xt = niceTicks(minOf(all), maxOf(all), 6), x = lin(xt.lo, xt.hi, m.l, c.W - m.r), bh = (c.H - m.t - m.b) / stats.length;
  xt.ticks.forEach(t => { S("line", {x1:x(t), x2:x(t), y1:m.t, y2:c.H - m.b, stroke:GRID}, c.svg); });
  xTicks(c, m, x, xt.ticks, fmtMoneyShort, "Gross profit over 3 months (bar = 80% range, dot = average)");
  S("line", {x1:x(stats[0].mean), x2:x(stats[0].mean), y1:m.t, y2:c.H - m.b, stroke:"#111827", "stroke-dasharray":"4 4"}, c.svg);
  stats.forEach((s, i) => { const cy = m.t + bh * (i + 0.5), col = i === 0 ? "#64748b" : s.rec ? PALETTE[2] : PALETTE[0];
    T(c.svg, m.l - 10, cy + 4, s.name, {"text-anchor":"end", "font-size":12, fill:"#374151", "font-weight": s.rec ? 700 : 400});
    const bar = S("rect", {x:x(s.p10), y:cy - 8, width:Math.max(2, x(s.p90) - x(s.p10)), height:16, fill:col, "fill-opacity":0.25, rx:3}, c.svg);
    S("circle", {cx:x(s.mean), cy:cy, r:6, fill:col, stroke:"#fff", "stroke-width":2}, c.svg);
    hover(bar, () => "<b>" + esc(s.name) + "</b><br>Average " + fmtMoney(s.mean) + "<br>80% range " + fmtMoney(s.p10) + " to " + fmtMoney(s.p90) + (i ? "<br>vs current: " + fmtSMoney(s.gain) + " on average; better in " + fmtPct0(s.better) + " of quarters" : "")); });
  $("ps-table").innerHTML = tbl(["Policy", "Average profit", "Bad quarter (10th pct)", "Good quarter (90th pct)", "Avg gain vs current", "Better than current in", "Worse in"],
    stats.map((s, i) => [s.name + (s.rec ? " *" : ""), fmtMoney(s.mean), fmtMoney(s.p10), fmtMoney(s.p90), i ? fmtSMoney(s.gain) : "-", i ? fmtPct0(s.better) : "-", i ? fmtPct0(s.worse) : "-"]),
    new Set(stats.filter(s => s.rec).map(s => s.name + " *"))) + '<p class="note">* recommended by the optimisers above. "Better/worse in" compares each simulated quarter with the same quarter under the current way of working.</p>';
  const bestP = stats.slice(1).reduce((b, s) => s.gain > b.gain ? s : b, {gain:0, name:null});
  $("ps-text").innerHTML = (bestP.name ? "<b>" + esc(bestP.name) + "</b> has the highest average gain: " + fmtSMoney(bestP.gain) + " a quarter, better than today in " + fmtPct0(bestP.better) +
    " of simulated quarters." : "No policy beats the current way of working on average under these assumptions.") +
    " The ranges overlap heavily: the number and mix of deals each quarter moves profit far more than any of these policies. " +
    "That is normal, and it is why the decision should rest on the average gain and the sensitivity analysis rather than on one quarter's result.";
}

/* ------------------------------------------------------------------ 5. targets */
let tgSeed = 99;
const PEOPLE = [...new Set(DATA.map(r => r.person))].sort();
let TGREC = null;
function runTargets() {
  const conf = +val("tg-conf") / 100, goal = +val("tg-goal"), nSim = +val("tg-n"), days = META.nextQDays, r = rng(tgSeed), team = new Float64Array(nSim);
  $("tg-conf-out").textContent = fmtPct0(conf);
  const ppl = PEOPLE.map(p => { const rows = DATA.filter(d => d.person === p), vals = rows.map(d => d.sale), lam = rows.length / META.ytdDays * days, sims = new Float64Array(nSim);
    for (let s = 0; s < nSim; s++) { const k = poisson(lam, r); let t = 0; for (let j = 0; j < k; j++) t += vals[Math.floor(r() * vals.length)]; sims[s] = t; team[s] += t; }
    const so = Array.from(sims).sort((a, b) => a - b);
    return {p, n:rows.length, lam, mean:mean(so), target:q(so, 1 - conf), stretch:q(so, 0.75), sims}; });
  const tsum = sum(ppl.map(o => o.target)), ts = Array.from(team).sort((a, b) => a - b);
  const pTeam = ts.filter(v => v >= tsum).length / nSim, pGoal = ts.filter(v => v >= goal).length / nSim, avgSale = mean(DATA.map(d => d.sale)), expCars = sum(ppl.map(o => o.lam));
  const needCars = goal / avgSale;
  TGREC = {ppl, tsum, pTeam, pGoal, goal, conf, needCars, expCars, teamMean:mean(ts)};
  $("tg-kpis").innerHTML = kpiHTML([["Sum of individual targets", fmtMoney(tsum), "team reaches it in " + fmtPct0(pTeam) + " of simulations", true],
    ["Expected team revenue", fmtMoney(mean(ts)), "80% range " + fmtMoney(q(ts, 0.1)) + " to " + fmtMoney(q(ts, 0.9))],
    ["Chance of the team goal", fmtPct0(pGoal), "goal " + fmtMoney(goal)],
    ["Cars needed for the goal", fmtN(needCars, 1), "vs " + fmtN(expCars, 1) + " at today's pace (" + (needCars > expCars ? "+" : "") + fmtN((needCars / expCars - 1) * 100, 0) + "%)"]]);
  const c = canvas("tg-chart", 300), m = {l:68, r:16, t:22, b:40}, top = maxOf(ppl.map(o => o.stretch)), yt = niceTicks(0, top * 1.05, 5), y = lin(yt.lo, yt.hi, c.H - m.b, m.t);
  yAxis(c, m, y, yt.ticks, fmtMoneyShort, "Revenue in " + META.nextQLabel);
  const bw = (c.W - m.l - m.r) / ppl.length, barW = Math.min(bw * 0.45, 70);
  ppl.forEach((o, i) => { const xc = m.l + bw * (i + 0.5);
    const bar = S("rect", {x:xc - barW / 2, y:y(o.target), width:barW, height:y(0) - y(o.target), fill:PALETTE[0], "fill-opacity":0.8, rx:2}, c.svg);
    S("line", {x1:xc - barW / 2 - 6, x2:xc + barW / 2 + 6, y1:y(o.stretch), y2:y(o.stretch), stroke:PALETTE[1], "stroke-width":2.5}, c.svg);
    S("circle", {cx:xc, cy:y(o.mean), r:5, fill:"#111827"}, c.svg);
    hover(bar, () => "<b>" + esc(o.p) + "</b><br>Target (" + fmtPct0(conf) + " chance): " + fmtMoney(o.target) + "<br>Expected: " + fmtMoney(o.mean) + "<br>Stretch (25% chance): " + fmtMoney(o.stretch));
    T(c.svg, xc, c.H - m.b + 16, o.p, {"text-anchor":"middle", "font-size":11, fill:"#374151"}); });
  S("line", {x1:m.l, x2:c.W - m.r, y1:c.H - m.b, y2:c.H - m.b, stroke:AXIS}, c.svg);
  legend(c, [{label:"Target", color:PALETTE[0]}, {label:"Stretch target", color:PALETTE[1], line:true}, {label:"Expected", color:"#111827"}], m.l, 12);
  $("tg-table").innerHTML = tbl(["Salesperson", "Sales so far", "Expected sales in " + META.nextQLabel, "Expected revenue", "Target (" + fmtPct0(conf) + " chance)", "Stretch (25% chance)"],
    ppl.map(o => [o.p, o.n, fmtN(o.lam, 1), fmtMoney(o.mean), {html:"<b>" + fmtMoney(o.target) + "</b>"}, fmtMoney(o.stretch)])) +
    '<p class="note">Targets are rounded only for display. People with few past sales have wider ranges, so their targets sit further below their expected revenue.</p>';
  $("tg-text").innerHTML = "Setting each target at a " + fmtPct0(conf) + " chance gives a team total of " + fmtMoney(tsum) + ", which the team as a whole reaches " + fmtPct0(pTeam) +
    " of the time: one person's good quarter often covers another's bad one. A team goal of " + fmtMoney(goal) + " needs about " + fmtN(needCars, 1) + " cars at today's average price; " +
    (pGoal >= 0.5 ? "that is in line with the current pace (" + fmtPct0(pGoal) + " chance)." : "that is ahead of the current pace and reached in only " + fmtPct0(pGoal) + " of simulations, so it needs more leads, a higher price mix or more staff.");
}

/* ------------------------------------------------------------------ 6. tornado */
let TNREC = null;
function renderTornado() {
  const a = A(), dec = val("tn-dec");
  let base, vars, title, decName;
  if (dec === "cap") {
    const cap = CAPREC.overall.cap === null ? 4 : CAPREC.overall.cap; decName = (CAPREC.overall.cap === null ? "a " : "the recommended ") + fmtN(cap, 1) + "% discount cap";
    const f = (o) => capEval(DATA, cap, o.k, o.sD, o.sL).gain * ANN * (o.vol || 1);
    base = f({k:a.k}); title = "Yearly gain from " + decName;
    const kLo = a.k > 0 ? a.k / 2 : 0, kHi = a.k > 0 ? a.k * 2 : 0.05;
    vars = [{name:"Customer response", lo:fmtN(kLo * 100, 1) + "%", hi:fmtN(kHi * 100, 1) + "% lost/pt", vLo:f({k:kLo}), vHi:f({k:kHi})},
      {name:"Deal volume", lo:"-25%", hi:"+25%", vLo:f({k:a.k, vol:0.75}), vHi:f({k:a.k, vol:1.25})},
      {name:"Discount levels", lo:"-25%", hi:"+25%", vLo:f({k:a.k, sD:0.75}), vHi:f({k:a.k, sD:1.25})},
      {name:"Car prices and costs", lo:"-10%", hi:"+10%", vLo:f({k:a.k, sL:0.9}), vHi:f({k:a.k, sL:1.1})}];
  } else {
    const t = APREC.best.t === null ? 0.3 : APREC.best.t; decName = (APREC.best.t === null ? "reviewing deals at risk " : "the recommended review rule, risk ") + fmtPct0(t) + "+";
    const f = (o) => apEval(t, Object.assign({}, a, o.a || {}), o).net * ANN * (o.vol || 1);
    base = f({}); title = "Yearly net benefit from " + decName;
    vars = [{name:"Review cost", lo:fmtMoney(a.cost * 0.5), hi:fmtMoney(a.cost * 2), vLo:f({sCost:0.5}), vHi:f({sCost:2})},
      {name:"Review success rate", lo:fmtPct0(a.succ / 2), hi:fmtPct0(Math.min(1, a.succ * 1.5)), vLo:f({a:{succ:a.succ / 2}}), vHi:f({a:{succ:Math.min(1, a.succ * 1.5)}})},
      {name:"Value of fixing a deal", lo:"-50%", hi:"+50%", vLo:f({sVal:0.5}), vHi:f({sVal:1.5})},
      {name:"Deals lost to delay", lo:fmtN(a.delay * 50, 1) + "%", hi:fmtN(a.delay > 0 ? a.delay * 200 : 5, 1) + "%", vLo:f({a:{delay:a.delay / 2}}), vHi:f({a:{delay:a.delay > 0 ? a.delay * 2 : 0.05}})},
      {name:"Deal volume", lo:"-25%", hi:"+25%", vLo:f({vol:0.75}), vHi:f({vol:1.25})}];
  }
  vars.forEach(v => { v.swing = Math.abs(v.vHi - v.vLo); v.flips = (Math.min(v.vLo, v.vHi) < 0 && base > 0) || (Math.max(v.vLo, v.vHi) > 0 && base <= 0); });
  vars.sort((p, q2) => q2.swing - p.swing);
  TNREC = {dec, base, vars, decName};
  const c = canvas("tn-chart", 80 + vars.length * 46), m = {l:190, r:150, t:30, b:44}, all = [base, 0]; vars.forEach(v => all.push(v.vLo, v.vHi));
  const xt = niceTicks(minOf(all), maxOf(all), 6), x = lin(xt.lo, xt.hi, m.l, c.W - m.r), bh = (c.H - m.t - m.b) / vars.length;
  xt.ticks.forEach(t => S("line", {x1:x(t), x2:x(t), y1:m.t, y2:c.H - m.b, stroke:GRID}, c.svg));
  xTicks(c, m, x, xt.ticks, fmtMoneyShort, title);
  S("line", {x1:x(0), x2:x(0), y1:m.t - 6, y2:c.H - m.b, stroke:"#dc2626", "stroke-width":1.5}, c.svg); T(c.svg, x(0), m.t - 10, "break-even", {"text-anchor":"middle", "font-size":11, fill:"#dc2626"});
  vars.forEach((v, i) => { const cy = m.t + bh * (i + 0.5);
    T(c.svg, m.l - 10, cy + 4, v.name, {"text-anchor":"end", "font-size":12.5, fill:"#374151", "font-weight":v.flips ? 700 : 400});
    [[v.vLo, v.lo, "#94a3b8"], [v.vHi, v.hi, PALETTE[0]]].forEach(([val2, lab, col]) => {
      const r2 = S("rect", {x:Math.min(x(base), x(val2)), y:cy - 11, width:Math.max(1.5, Math.abs(x(val2) - x(base))), height:22, fill:col, "fill-opacity":0.85}, c.svg);
      hover(r2, () => "<b>" + esc(v.name) + ": " + esc(lab) + "</b><br>" + esc(title) + ": " + fmtSMoney(val2) + "<br>(base case " + fmtSMoney(base) + ")"); });
    T(c.svg, c.W - m.r + 8, cy + 4, v.lo + " / " + v.hi, {"font-size":11, fill:TXT}); });
  S("line", {x1:x(base), x2:x(base), y1:m.t, y2:c.H - m.b, stroke:"#111827", "stroke-width":2}, c.svg);
  legend(c, [{label:"Low value", color:"#94a3b8"}, {label:"High value", color:PALETTE[0]}, {label:"Base case", color:"#111827", line:true}], m.l, 14);
  const flips = vars.filter(v => v.flips);
  $("tn-text").innerHTML = "Base case: " + esc(title.charAt(0).toLowerCase() + title.slice(1)) + " is " + fmtSMoney(base) + ". The biggest driver is <b>" + esc(vars[0].name.toLowerCase()) + "</b>. " +
    (flips.length ? "<b>" + esc((s0 => s0.charAt(0).toUpperCase() + s0.slice(1))(flips.map(v => v.name.toLowerCase()).join(" and "))) + "</b> can flip the decision on its own, so measure " + (flips.length > 1 ? "those" : "it") + " before committing." :
      "No single assumption flips the decision within these ranges, so the recommendation is fairly robust.");
}

/* ------------------------------------------------------------------ 7. recommendations */
function renderRecs() {
  const a = A(), cp = CAPREC, ap = APREC, st = STREC, tg = TGREC, profitYr = sum(DATA.map(r => r.profit)) * ANN, recs = [];
  // 1 discount
  if (cp.overall.cap === null) recs.push({cls:"", h:"Keep the current discount practice", p:"No discount cap pays off if " + fmtN(a.k * 100, 1) + "% of affected deals are lost per point of discount removed.",
    c:"Revisit if lost-quote data shows customers are less price-sensitive than assumed."});
  else { const small = cp.gainYr < 0.01 * profitYr;
    recs.push({cls:small ? "warn" : "good", h:(small ? "Optional: " : "") + "Cap discounts at " + fmtN(cp.overall.cap, 1) + "% of list price",
      p:"Expected " + fmtSMoney(cp.overall.gain * ANN) + " a year (" + fmtN(cp.overall.gain * ANN / profitYr * 100, 1) + "% of profit), affecting " + cp.overall.aff + " of " + N + " past deals.",
      c:"Low confidence: rests entirely on the customer-response assumption. It stops paying off above " + fmtN(cp.beK * 100, 1) + "% of deals lost per point (assumed " + fmtN(a.k * 100, 1) + "%). Pilot it and record lost quotes first."}); }
  // 2 approval
  if (ap.best.t === null) recs.push({cls:"", h:"Do not add manager reviews", p:"At a " + ap.line + "% low-margin line, review costs and lost deals outweigh the margin recovered.", c:"Revisit if reviews become cheaper or more effective."});
  else recs.push({cls:ap.auc >= 0.7 ? "good" : "warn", h:"Send deals with low-margin risk of " + fmtPct0(ap.best.t) + "+ to a manager",
    p:"About " + fmtN(ap.best.flag / META.ytdDays * 30.4, 1) + " reviews a month, catching " + ap.best.caught + " of " + AP().nLow + " low-margin deals; expected net " + fmtSMoney(ap.netYr) + " a year.",
    c:(ap.auc >= 0.7 ? "Medium confidence: the risk model is usable (AUC " + fmtN(ap.auc, 2) + ")" : "Low confidence: the risk model is weak at this line (AUC " + fmtN(ap.auc, 2) + ")") + ". Log review outcomes to check the success-rate assumption."});
  // 3 stock
  const top = st.items.map((it, i) => ({it, u:st.sol.x[i]})).filter(o => o.u > 0).sort((p, q2) => q2.u - p.u).slice(0, 3);
  recs.push({cls:"", h:"Stock " + sum(st.sol.x) + " cars over the next " + st.months + " months with a " + fmtMoney(st.B) + " budget",
    p:(top.length ? "Prioritise " + top.map(o => o.u + " " + esc(o.it.make) + " " + o.it.type.toLowerCase()).join(", ") + ". " : "") + "Expected gross profit " + fmtMoney(st.sol.profit) + ". " +
      (st.marginal < 1 ? "More budget adds nothing: demand is the limit." : "Each extra $10,000 of budget adds about " + fmtMoney(st.marginal) + "."),
    c:"Medium confidence: demand per segment comes from only a few past sales each, and holding costs are not included."});
  // 4 targets
  recs.push({cls:"", h:"Set " + META.nextQLabel + " targets at a " + fmtPct0(tg.conf) + " chance of success",
    p:"Individual targets add up to " + fmtMoney(tg.tsum) + "; " + tg.ppl.map(o => esc(o.p.split(" ")[0]) + " " + fmtMoneyShort(o.target)).join(", ") + ".",
    c:"A team goal of " + fmtMoney(tg.goal) + " has a " + fmtPct0(tg.pGoal) + " chance at today's pace. Targets reflect past pace only, not leads or territory."});
  // 5 sensitivity
  const tn = TNREC; if (tn) recs.push({cls:tn.vars.some(v => v.flips) ? "warn" : "good", h:"Before acting: test the assumption that matters most",
    p:"For " + esc(tn.decName) + ", the biggest driver is " + esc(tn.vars[0].name.toLowerCase()) + "." + (tn.vars.some(v => v.flips) ? " " + tn.vars.filter(v => v.flips).map(v => esc(v.name)).join(" and ") + " can flip the decision." : ""),
    c:"Start collecting lost-quote and review-outcome data now; it turns the weakest assumptions into measurements."});
  $("rec-list").innerHTML = recs.map(r => '<div class="rec ' + r.cls + '"><h4>' + r.h + "</h4><p>" + r.p + '</p><p class="conf">' + r.c + "</p></div>").join("");
}

/* ------------------------------------------------------------------ wiring */
function renderAll() { showAssumptions(); safe("discount", renderDiscount); safe("approval", () => renderApproval(false)); safe("stock", renderStock);
  safe("policies", runPolicies); safe("targets", runTargets); safe("tornado", renderTornado); safe("recommendations", renderRecs); }
function setup() {
  $("sub").textContent = META.n + " closed deals, " + META.minDate + " to " + META.maxDate + ". Change the assumptions and every recommendation updates.";
  document.querySelectorAll(".tq").forEach(e => e.textContent = META.nextQLabel);
  fillSelect("as-line", META.lines.map(l => [l, "Below " + l + "% margin"]));
  setDefaults();
  ["as-k", "as-cost", "as-succ", "as-delay", "as-line"].forEach(id => $(id).addEventListener("input", renderAll));
  $("as-reset").addEventListener("click", () => { setDefaults(); renderAll(); });
  fillSelect("dp-seg", [["all", "One cap for all deals"], ["type", "Separate cap for new and used"], ["make", "Separate cap per make"]], "all");
  $("dp-seg").addEventListener("input", () => { safe("discount", renderDiscount); safe("recommendations", renderRecs); });
  $("ap-t").addEventListener("input", () => safe("approval", () => renderApproval(true)));
  $("ap-best").addEventListener("click", () => safe("approval", () => renderApproval(false)));
  fillSelect("st-months", [[3, "Next 3 months"], [6, "Next 6 months"]], 3);
  fillSelect("st-share", [[0, "No limit"], [0.5, "50%"], [0.4, "40%"], [0.3, "30%"]], 0);
  $("st-mult").value = 1; stockBudgetRange(); $("st-budget").value = META.defaultBudget;
  const stockRun = () => { safe("stock", renderStock); safe("recommendations", renderRecs); };
  $("st-months").addEventListener("input", () => { stockBudgetRange(); stockRun(); });
  $("st-mult").addEventListener("input", () => { stockBudgetRange(); stockRun(); });
  ["st-budget", "st-share"].forEach(id => $(id).addEventListener("input", stockRun));
  fillSelect("ps-n", [[2000, "2,000"], [5000, "5,000"], [20000, "20,000"]], 5000);
  $("ps-n").addEventListener("input", () => safe("policies", runPolicies));
  $("ps-run").addEventListener("click", () => { psSeed = (psSeed * 1103515245 + 12345) >>> 0; safe("policies", runPolicies); });
  fillSelect("tg-n", [[2000, "2,000 simulations"], [5000, "5,000 simulations"], [20000, "20,000 simulations"]], 5000);
  $("tg-note").textContent = META.nextQLabel + " has " + META.nextQDays + " days. Each person's revenue is simulated from their own pace and their own past deals; the target is the amount they reach with the chosen probability.";
  const teamExp = sum(PEOPLE.map(p => { const rows = DATA.filter(d => d.person === p); return rows.length / META.ytdDays * META.nextQDays * mean(rows.map(d => d.sale)); }));
  $("tg-goal").value = Math.round(teamExp * 1.1 / 10000) * 10000;
  ["tg-conf", "tg-goal", "tg-n"].forEach(id => $(id).addEventListener("input", () => { safe("targets", runTargets); safe("recommendations", renderRecs); }));
  fillSelect("tn-dec", [["cap", "Discount cap"], ["review", "Manager review rule"]], "cap");
  $("tn-dec").addEventListener("input", () => { safe("tornado", renderTornado); safe("recommendations", renderRecs); });
}
safe("setup", setup);
renderAll();
let resizeTimer = null;
window.addEventListener("resize", () => { clearTimeout(resizeTimer); resizeTimer = setTimeout(renderAll, 150); });
</script>
</body>
</html>
"""

# ----------------------------------------------------------------------------
# 6. SAVE, PRINT THE DEFAULT RECOMMENDATIONS, OPEN
# ----------------------------------------------------------------------------
page = PAGE.replace("__RECORDS_JSON__", records_json).replace("__PAYLOAD_JSON__", payload_json)
output = folder / "sales_prescriptive_report.html"
output.write_text(page, encoding="utf-8")

print(f"Report saved to {output}\n")
print(f"DEFAULT RECOMMENDATIONS (change the assumptions in the report to see how they move)")
if cap_def[0] is None:
    print(f" - Discount cap: none pays off when {DEFAULT_K:g}% of deals are lost per point of discount removed.")
else:
    print(f" - Discount cap: {cap_def[0]:.1f}% of list price, expected {money(cap_def[1] * ANNUAL)} a year "
          f"(assumes {DEFAULT_K:g}% of affected deals lost per point removed).")
if appr_def[0] is None:
    print(" - Manager review: not worth it under the default assumptions.")
else:
    print(f" - Manager review: deals with low-margin risk of {appr_def[0]:.0%} or more "
          f"(line {DEFAULT_LINE:g}%), expected net {money(appr_def[1] * ANNUAL)} a year.")
bought = ", ".join(f"{x} {i['make']} {i['type'].lower()}" for x, i in zip(x_def, items3) if x)
print(f" - Stock, next 3 months, {money(default_budget)} budget (scipy MILP): {bought}; expected profit {money(p_def)}.")
print(" - Targets, policy comparison and sensitivity: see the report (they are simulated in the browser).\n")
webbrowser.open(output.as_uri())
