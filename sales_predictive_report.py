"""
Car dealer sales: PREDICTIVE analysis report  ("what is likely to happen next?").

What you get (one self-contained HTML file that opens in your browser):
  1. Key predictive findings, written automatically from the results.
  2. Sales forecast: six forecasting methods, tested on past months they had not seen
     (a "backtest"), with 80% and 95% ranges for the next four months.
  3. Monte Carlo simulator: simulates thousands of possible future months and gives the
     chance of reaching a target you choose.
  4. Salesperson year-end projections, also simulated, with each person's chance of hitting a target.
  5. Deal calculator: enter a car, price and discount and get the predicted gross profit and margin
     with a range, the break-even discount and similar past deals.
  6. Model evaluation: every model is scored on sales it was NOT trained on (leave-one-out
     cross-validation) and compared with a simple baseline. Includes classifiers that flag
     low-margin deals and that try to predict the payment method.

How to run (Terminal, inside the folder that holds this file and car_dealer_sales.xlsx):
    pip install pandas openpyxl numpy scipy
    python3 sales_predictive_report.py

No scikit-learn needed: the models are written out with numpy so you can read every step.
"""
import html as htmllib
import json
import math
import re
import webbrowser
from pathlib import Path

import numpy as np
import pandas as pd
from scipy import stats

LOW_LINES = [6.0, 8.0, 10.0, 12.0]   # margin lines (%) tested for "flag a low-margin deal"
DEFAULT_LINE = 8.0                    # line shown first in the report (all lines are compared side by side)
MIN_TRAIN = 4        # the backtest starts forecasting once this many months are available
HORIZON = 4          # how many months ahead to forecast
TREE_DEPTH = 3       # maximum depth of the decision trees
MIN_LEAF = 5         # smallest number of sales allowed in a tree leaf
RIDGE = 1.0          # small penalty that keeps the logistic regression stable with few sales

# ----------------------------------------------------------------------------
# 1. READ THE EXCEL FILE
# ----------------------------------------------------------------------------
folder = Path(__file__).parent
excel_file = folder / "car_dealer_sales.xlsx"
raw = pd.read_excel(excel_file, sheet_name="Sales")
raw = raw[raw["Sale ID"].astype(str).str.startswith("S")].reset_index(drop=True)  # drop TOTAL row / note
raw["Date"] = pd.to_datetime(raw["Date"])

df = pd.DataFrame({
    "id": raw["Sale ID"].astype(str),
    "date": raw["Date"],
    "person": raw["Salesperson"].astype(str),
    "make": raw["Make"].astype(str),
    "model": raw["Model"].astype(str),
    "type": raw["Type"].astype(str),
    "pay": raw["Payment"].astype(str),
    "cost": raw["Dealer Cost ($)"].astype(float),
    "list": raw["List Price ($)"].astype(float),
    "disc": raw["Discount ($)"].astype(float),
    "sale": raw["Sale Price ($)"].astype(float),
    "profit": raw["Gross Profit ($)"].astype(float),
}).sort_values("date").reset_index(drop=True)
df["vehicle"] = df["make"] + " " + df["model"]
df["margin"] = df["profit"] / df["sale"] * 100
df["discPct"] = df["disc"] / df["list"] * 100
df["ym"] = df["date"].dt.year * 100 + df["date"].dt.month
n = len(df)


# ----------------------------------------------------------------------------
# 2. SMALL HELPERS
# ----------------------------------------------------------------------------
def clean(o):
    """numpy -> plain Python, NaN/inf -> None, so the results can be written as JSON."""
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


def esc(s):
    return htmllib.escape(str(s))


def money(v):
    return ("-" if v < 0 else "") + f"${abs(v):,.0f}"


def pct(v, d=0):
    return f"{v:.{d}f}%"


# ----------------------------------------------------------------------------
# 3. MONTHLY SERIES
# ----------------------------------------------------------------------------
max_date = df["date"].max()
periods = pd.period_range(df["date"].min().to_period("M"), max_date.to_period("M"), freq="M")
partial = max_date.day < max_date.days_in_month          # is the last month incomplete?
full_periods = periods[:-1] if partial else periods
METRICS = {"sale": "sale", "units": None, "profit": "profit"}


def monthly(col):
    g = df.groupby(df["date"].dt.to_period("M"))
    s = g.size() if col is None else g[col].sum()
    return s.reindex(periods, fill_value=0).astype(float)


monthly_all = {k: monthly(c) for k, c in METRICS.items()}
series = {k: v.loc[full_periods].to_numpy() for k, v in monthly_all.items()}
labels = [p.strftime("%b %y") for p in full_periods]
labels_full = [p.strftime("%B %Y") for p in full_periods]
fc_periods = [full_periods[-1] + i for i in range(1, HORIZON + 1)]
fc_labels = [p.strftime("%b %y") for p in fc_periods]
fc_labels_full = [p.strftime("%B %Y") for p in fc_periods]

# A month far above the others (1.5 x IQR rule on revenue) can be swapped for a typical month
rev = series["sale"]
q1, q3 = np.percentile(rev, [25, 75])
spike_idx = int(rev.argmax()) if rev.max() > q3 + 1.5 * (q3 - q1) else None
adjusted = {}
for k, y in series.items():
    a = y.copy()
    if spike_idx is not None:
        a[spike_idx] = float(np.median(np.delete(y, spike_idx)))
    adjusted[k] = a

partial_info = None
if partial:
    days_obs, dim = max_date.day, max_date.days_in_month
    to_date = {k: float(monthly_all[k].iloc[-1]) for k in METRICS}
    partial_info = {"label": periods[-1].strftime("%b %y"), "labelFull": periods[-1].strftime("%B %Y"),
                    "days": days_obs, "dim": dim, "toDate": to_date,
                    "runRate": {k: v * dim / days_obs for k, v in to_date.items()}}


# ----------------------------------------------------------------------------
# 4. FORECASTING METHODS
#    Each takes the history y and returns the next h forecasts.
# ----------------------------------------------------------------------------
def f_naive(y, h):
    return np.repeat(y[-1], h)


def f_mean(y, h):
    return np.repeat(y.mean(), h)


def f_ma3(y, h):
    return np.repeat(y[-3:].mean(), h)


def f_trend(y, h):
    t = np.arange(len(y))
    slope, icpt = np.polyfit(t, y, 1)
    return icpt + slope * np.arange(len(y), len(y) + h)


def ses_run(y, alpha):
    level, sse = y[0], 0.0
    for v in y[1:]:
        e = v - level
        sse += e * e
        level += alpha * e
    return level, sse


def f_ses(y, h):
    """Simple exponential smoothing; alpha chosen to minimise the in-sample one-step error."""
    alpha = min(np.arange(0.05, 1.0001, 0.05), key=lambda a: ses_run(y, a)[1])
    return np.repeat(ses_run(y, alpha)[0], h)


def holt_run(y, a, b):
    level, trend, sse = y[0], y[1] - y[0], 0.0
    for v in y[1:]:
        e = v - (level + trend)
        sse += e * e
        new_level = a * v + (1 - a) * (level + trend)
        trend = b * (new_level - level) + (1 - b) * trend
        level = new_level
    return level, trend, sse


def f_holt(y, h):
    """Holt's linear trend smoothing; alpha and beta chosen on the history."""
    best = min(((a, b) for a in np.arange(0.1, 1.0001, 0.1) for b in np.arange(0.05, 0.5001, 0.05)),
               key=lambda ab: holt_run(y, *ab)[2])
    level, trend, _ = holt_run(y, *best)
    return level + trend * np.arange(1, h + 1)


METHODS = {"naive": f_naive, "mean": f_mean, "ma3": f_ma3, "trend": f_trend, "ses": f_ses, "holt": f_holt}
METHOD_NAMES = {"naive": "Naive (repeat last month)", "mean": "Average of past months",
                "ma3": "3-month moving average", "trend": "Linear trend",
                "ses": "Simple exponential smoothing", "holt": "Holt's trend smoothing"}
Z80, Z95 = stats.norm.ppf(0.90), stats.norm.ppf(0.975)


def run_method(fn, y_train, y_true):
    """Backtest: forecast each month from May onwards using only the months before it."""
    bt = np.array([max(0.0, fn(y_train[:t], 1)[0]) for t in range(MIN_TRAIN, len(y_train))])
    err = y_true[MIN_TRAIN:] - bt                       # actual - forecast
    mae, rmse = float(np.abs(err).mean()), float(np.sqrt((err ** 2).mean()))
    fc = np.maximum(0.0, fn(y_train, HORIZON))
    width = rmse * np.sqrt(np.arange(1, HORIZON + 1))   # ranges widen further ahead
    return {"mae": mae, "rmse": rmse, "bias": float(err.mean()), "bt": bt, "fc": fc,
            "lo80": np.maximum(0, fc - Z80 * width), "hi80": fc + Z80 * width,
            "lo95": np.maximum(0, fc - Z95 * width), "hi95": fc + Z95 * width}


settings = ["keep"] + (["adjust"] if spike_idx is not None else [])
fc_results, fc_best = {}, {}
for met in METRICS:
    fc_results[met], fc_best[met] = {}, {}
    for st in settings:
        y_train = adjusted[met] if st == "adjust" else series[met]
        res = {k: run_method(fn, y_train, series[met]) for k, fn in METHODS.items()}
        fc_results[met][st] = res
        fc_best[met][st] = min(res, key=lambda k: res[k]["mae"])


# ----------------------------------------------------------------------------
# 5. REGRESSION: PREDICT GROSS PROFIT OF A DEAL
#    Dealer cost is deliberately NOT a predictor: once cost is known, profit is plain arithmetic
#    (sale price - cost). The model is for estimating profit before the cost is known.
# ----------------------------------------------------------------------------
def ref_level(col):
    counts = df[col].value_counts()
    return sorted(counts[counts == counts.max()].index)[0]


def num_term(key, label, scale=1.0):
    return {"kind": "num", "key": key, "label": label, "scale": scale}


def cat_term(key, label):
    ref = ref_level(key)
    return {"kind": "cat", "key": key, "label": label, "ref": ref,
            "levels": [lv for lv in sorted(df[key].unique()) if lv != ref]}


T_LIST = num_term("list", "List price ($ thousands)", 1000.0)
T_DISC = num_term("discPct", "Discount (% of list price)")
T_TYPE, T_MAKE = cat_term("type", "Type"), cat_term("make", "Make")
T_PAY, T_PERSON = cat_term("pay", "Payment"), cat_term("person", "Salesperson")


def design(d, terms):
    cols, names = [np.ones(len(d))], ["Intercept"]
    for t in terms:
        if t["kind"] == "num":
            cols.append(d[t["key"]].to_numpy() / t["scale"])
            names.append(t["label"])
        else:
            for lv in t["levels"]:
                cols.append((d[t["key"]] == lv).astype(float).to_numpy())
                names.append(f"{t['label']}: {lv} (vs {t['ref']})")
    return np.column_stack(cols), names


def fit_ols(X, y):
    nobs, k = X.shape
    V = np.linalg.inv(X.T @ X)
    beta = V @ X.T @ y
    resid = y - X @ beta
    dof = nobs - k
    s2 = float(resid @ resid) / dof
    h = np.einsum("ij,jk,ik->i", X, V, X)                     # leverage
    e_loo = resid / (1 - h)                                    # leave-one-out error, exact shortcut
    s2_del = (dof * s2 - resid ** 2 / (1 - h)) / (dof - 1)     # error variance without sale i
    covered = np.abs(e_loo) <= stats.t.ppf(0.975, dof - 1) * np.sqrt(s2_del / (1 - h))
    tss = float(((y - y.mean()) ** 2).sum())
    r2 = 1 - float(resid @ resid) / tss
    se = np.sqrt(np.diag(V) * s2)
    tcrit = stats.t.ppf(0.975, dof)
    return {"beta": beta, "V": V, "s": math.sqrt(s2), "dof": dof, "r2": r2,
            "adjR2": 1 - (1 - r2) * (nobs - 1) / dof if k > 1 else 0.0,
            "looPred": y - e_loo, "looMae": float(np.abs(e_loo).mean()),
            "looRmse": float(np.sqrt((e_loo ** 2).mean())), "coverage": float(covered.mean()),
            "se": se, "p": 2 * stats.t.sf(np.abs(beta / se), dof), "lo": beta - tcrit * se, "hi": beta + tcrit * se,
            "t80": stats.t.ppf(0.90, dof), "t95": tcrit}


REG_SPECS = [("base", "Baseline: average profit", []),
             ("m1", "List price only", [T_LIST]),
             ("m2", "List price + discount", [T_LIST, T_DISC]),
             ("m3", "List price + discount + type + make", [T_LIST, T_DISC, T_TYPE, T_MAKE]),
             ("m4", "Full: + payment + salesperson", [T_LIST, T_DISC, T_TYPE, T_MAKE, T_PAY, T_PERSON])]
y_profit = df["profit"].to_numpy()
reg_models = []
for key, name, terms in REG_SPECS:
    X, names = design(df, terms)
    fit = fit_ols(X, y_profit)
    fit.update({"key": key, "name": name, "terms": terms, "colNames": names, "k": X.shape[1]})
    reg_models.append(fit)
reg_base = reg_models[0]
reg_best = min(reg_models, key=lambda m: m["looMae"])


# ----------------------------------------------------------------------------
# 6. CLASSIFICATION: HIGH-MARGIN DEALS AND PAYMENT METHOD
# ----------------------------------------------------------------------------
LOGIT_TERMS = [T_DISC, T_LIST, T_TYPE, T_MAKE]


def logit_stdz(d):
    return {t["key"]: (float(d[t["key"]].mean()), float(d[t["key"]].std(ddof=0)))
            for t in LOGIT_TERMS if t["kind"] == "num"}


def logit_design(d, stdz):
    cols = [np.ones(len(d))]
    for t in LOGIT_TERMS:
        if t["kind"] == "num":
            m, s = stdz[t["key"]]
            cols.append((d[t["key"]].to_numpy() - m) / s)
        else:
            for lv in t["levels"]:
                cols.append((d[t["key"]] == lv).astype(float).to_numpy())
    return np.column_stack(cols)


def fit_logit(X, y, lam=RIDGE):
    """Logistic regression by Newton's method with a small ridge penalty (intercept not penalised)."""
    beta = np.zeros(X.shape[1])
    pen = np.full(X.shape[1], lam)
    pen[0] = 0.0
    for _ in range(100):
        p = 1 / (1 + np.exp(-(X @ beta)))
        grad = X.T @ (y - p) - pen * beta
        hess = (X.T * (p * (1 - p))) @ X + np.diag(pen)
        step = np.linalg.solve(hess, grad)
        beta += step
        if np.abs(step).max() < 1e-10:
            break
    return beta


def gini(counts):
    tot = counts.sum()
    return 1.0 - float(((counts / tot) ** 2).sum()) if tot else 0.0


def tree_features(d, cats):
    cols = [d["discPct"].to_numpy(), d["list"].to_numpy()]
    meta = [{"name": "Discount", "kind": "num", "fmt": "pct"}, {"name": "List price", "kind": "num", "fmt": "money"}]
    for key, label in cats:
        for lv in sorted(df[key].unique()):
            cols.append((d[key] == lv).astype(float).to_numpy())
            meta.append({"name": f"{label} is {lv}", "neg": f"{label} is not {lv}", "kind": "bin"})
    return np.column_stack(cols), meta


def build_tree(F, y, ncls, depth=0):
    """CART decision tree using Gini impurity."""
    counts = np.bincount(y, minlength=ncls)
    node = {"n": int(len(y)), "counts": counts.tolist(), "pred": int(counts.argmax())}
    if depth >= TREE_DEPTH or len(y) < 2 * MIN_LEAF or (counts > 0).sum() == 1:
        return node
    parent, best = gini(counts), None
    for j in range(F.shape[1]):
        vals = np.unique(F[:, j])
        for thr in (vals[:-1] + vals[1:]) / 2:
            left = F[:, j] <= thr
            nl = int(left.sum())
            if nl < MIN_LEAF or len(y) - nl < MIN_LEAF:
                continue
            cl = np.bincount(y[left], minlength=ncls)
            imp = (nl * gini(cl) + (len(y) - nl) * gini(counts - cl)) / len(y)
            if best is None or imp < best[0] - 1e-12:
                best = (imp, j, float(thr))
    if best is None or parent - best[0] < 1e-9:
        return node
    _, j, thr = best
    left = F[:, j] <= thr
    node.update({"feat": j, "thr": thr,
                 "left": build_tree(F[left], y[left], ncls, depth + 1),
                 "right": build_tree(F[~left], y[~left], ncls, depth + 1)})
    return node


def tree_leaf(node, x):
    while "feat" in node:
        node = node["left"] if x[node["feat"]] <= node["thr"] else node["right"]
    return node


def tree_rules(node, meta, classes, path=()):
    if "feat" not in node:
        c = np.array(node["counts"])
        return [{"path": list(path), "n": node["n"], "pred": classes[node["pred"]],
                 "share": float(c.max() / c.sum()), "counts": node["counts"]}]
    m, t = meta[node["feat"]], node["thr"]
    if m["kind"] == "num":
        v = f"{t:.2f}%" if m["fmt"] == "pct" else f"${t:,.0f}"
        lt, gt = f"{m['name']} <= {v}", f"{m['name']} > {v}"
    else:
        lt, gt = m["neg"], m["name"]
    return (tree_rules(node["left"], meta, classes, path + (lt,)) +
            tree_rules(node["right"], meta, classes, path + (gt,)))


def auc(y, p):
    r = stats.rankdata(p)
    n1 = int(y.sum())
    n0 = len(y) - n1
    return float((r[y == 1].sum() - n1 * (n1 + 1) / 2) / (n1 * n0)) if n1 and n0 else float("nan")


def binary_scores(y, pred, prob=None):
    tp = int(((pred == 1) & (y == 1)).sum())
    tn = int(((pred == 0) & (y == 0)).sum())
    fp = int(((pred == 1) & (y == 0)).sum())
    fn = int(((pred == 0) & (y == 1)).sum())
    return {"acc": (tp + tn) / len(y), "sens": tp / (tp + fn) if tp + fn else float("nan"),
            "spec": tn / (tn + fp) if tn + fp else float("nan"),
            "auc": auc(y, prob) if prob is not None else 0.5, "cm": [[tn, fp], [fn, tp]]}


# 6a. Flag low-margin deals: baseline vs logistic regression vs decision tree (leave-one-out),
#     repeated for several margin lines so you can see where prediction works and where it does not.
low_cats = [("type", "Type"), ("make", "Make"), ("pay", "Payment"), ("person", "Salesperson")]
F_low, meta_low = tree_features(df, low_cats)


def classify_line(line):
    y = (df["margin"] < line).astype(int).to_numpy()          # 1 = low-margin deal
    classes = [f"Margin {line:g}% or more", f"Margin below {line:g}%"]
    p_logit = np.zeros(n)
    for i in range(n):
        tr = df.drop(index=i)
        sz = logit_stdz(tr)
        b = fit_logit(logit_design(tr, sz), y[tr.index.to_numpy()])
        p_logit[i] = 1 / (1 + np.exp(-(logit_design(df.iloc[[i]], sz) @ b)[0]))
    p_tree = np.zeros(n)
    for i in range(n):
        mask = np.arange(n) != i
        leaf = tree_leaf(build_tree(F_low[mask], y[mask], 2), F_low[i])
        p_tree[i] = leaf["counts"][1] / leaf["n"]
    major = int(y.mean() >= 0.5)
    results = [
        dict(name="Baseline: always guess the most common class", **binary_scores(y, np.full(n, major))),
        dict(name="Logistic regression", **binary_scores(y, (p_logit >= 0.5).astype(int), p_logit)),
        dict(name=f"Decision tree (depth {TREE_DEPTH})", **binary_scores(y, (p_tree > 0.5).astype(int), p_tree)),
    ]
    best = max(results[1:], key=lambda r: (r["auc"], r["acc"]))
    sz = logit_stdz(df)
    beta = fit_logit(logit_design(df, sz), y)
    odds = []
    j = 1
    for t in LOGIT_TERMS:
        if t["kind"] == "num":
            if t["key"] == "discPct":
                odds.append({"name": "Each +1 percentage point of discount", "or": math.exp(beta[j] / sz[t["key"]][1])})
            else:
                odds.append({"name": "Each +$1,000 of list price", "or": math.exp(beta[j] * 1000 / sz[t["key"]][1])})
            j += 1
        else:
            for lv in t["levels"]:
                odds.append({"name": f"{t['label']}: {lv} (vs {t['ref']})", "or": math.exp(beta[j])})
                j += 1
    return {"line": line, "share": float(y.mean()), "nLow": int(y.sum()), "classes": classes, "results": results,
            "best": best["name"], "beta": beta, "stdz": sz, "odds": odds,
            "rules": tree_rules(build_tree(F_low, y, 2), meta_low, ["Not low margin", "Low margin"])}


low_by_line = {f"{line:g}": classify_line(line) for line in LOW_LINES}


# 6b. Payment method: baseline vs decision tree (leave-one-out)
pay_classes = sorted(df["pay"].unique())
y_pay = np.array([pay_classes.index(v) for v in df["pay"]])
F_pay, meta_pay = tree_features(df, [("type", "Type"), ("make", "Make"), ("person", "Salesperson")])
pred_pay = np.array([tree_leaf(build_tree(F_pay[np.arange(n) != i], y_pay[np.arange(n) != i], len(pay_classes)),
                               F_pay[i])["pred"] for i in range(n)])
pay_major = int(np.bincount(y_pay).argmax())
pay_results = []
for name, pred in [("Baseline: always guess " + pay_classes[pay_major], np.full(n, pay_major)),
                   (f"Decision tree (depth {TREE_DEPTH})", pred_pay)]:
    recall = {c: float((pred[y_pay == k] == k).mean()) for k, c in enumerate(pay_classes)}
    pay_results.append({"name": name, "acc": float((pred == y_pay).mean()), "recall": recall})
pay_tree_rules = tree_rules(build_tree(F_pay, y_pay, len(pay_classes)), meta_pay, pay_classes)

# ----------------------------------------------------------------------------
# 7. AUTOMATIC FINDINGS
# ----------------------------------------------------------------------------
findings = []
eval_from, eval_to = labels_full[MIN_TRAIN], labels_full[-1]
r_keep = fc_results["sale"]["keep"]
b_keep = fc_best["sale"]["keep"]
best_r, naive_r = r_keep[b_keep], r_keep["naive"]
nxt = 1 if partial else 0           # index of the first forecast month that has no data at all
findings.append(
    f"<b>Revenue forecast:</b> in a backtest on {eval_from} to {eval_to} (each month forecast using only "
    f"earlier months), the most accurate method was <b>{esc(METHOD_NAMES[b_keep])}</b>, off by {money(best_r['mae'])} "
    f"a month on average" +
    (f", {1 - best_r['mae'] / naive_r['mae']:.0%} less error than simply repeating last month ({money(naive_r['mae'])})."
     if b_keep != "naive" else ". Simply repeating last month beat the more complex methods.") +
    f" It forecasts <b>{money(best_r['fc'][nxt])}</b> for {fc_labels_full[nxt]} "
    f"(80% range {money(best_r['lo80'][nxt])} to {money(best_r['hi80'][nxt])}).")
if partial_info:
    rr, td = partial_info["runRate"]["sale"], partial_info["toDate"]["sale"]
    findings.append(
        f"<b>{partial_info['labelFull']} so far:</b> {money(td)} in the first {partial_info['days']} days, a full-month "
        f"run rate of about {money(rr)}, against a forecast of {money(best_r['fc'][0])} "
        f"(80% range {money(best_r['lo80'][0])} to {money(best_r['hi80'][0])}). "
        + ("The month is tracking within the forecast range." if best_r["lo80"][0] <= rr <= best_r["hi80"][0]
           else "The month is tracking outside the 80% forecast range, which is worth watching."))
findings.append(
    f"<b>Forecast ranges are wide.</b> There are only {len(labels)} full months and {len(labels) - MIN_TRAIN} backtest "
    f"months, so the ranking of methods is itself uncertain, and seasonality (for example a busy December) cannot be "
    f"detected without at least two years of data.")
if spike_idx is not None:
    b_adj = fc_best["sale"]["adjust"]
    mae_adj = fc_results["sale"]["adjust"][b_adj]["mae"]
    findings.append(
        f"<b>{labels_full[spike_idx]} is an unusual month</b> ({money(series['sale'][spike_idx])} revenue, an outlier "
        f"under the 1.5 x IQR rule). Replacing it with a typical month before forecasting "
        + (f"lowers the best backtest error to {money(mae_adj)} ({esc(METHOD_NAMES[b_adj])})."
           if mae_adj < best_r["mae"] - 1e-6 else
           f"does not improve accuracy (best error {money(mae_adj)} vs {money(best_r['mae'])}).")
        + " Try both settings in the forecast chart.")
m_full = reg_models[-1]
findings.append(
    f"<b>Deal profit model:</b> the best model on unseen sales is <b>{esc(reg_best['name'])}</b>. Its predictions were "
    f"off by {money(reg_best['looMae'])} per deal on average, {1 - reg_best['looMae'] / reg_base['looMae']:.0%} better than "
    f"guessing the average profit ({money(reg_base['looMae'])}). Its 95% ranges contained the real profit for "
    f"{reg_best['coverage']:.0%} of the held-out sales." +
    (f" The full model fits the known sales better (R&sup2; {m_full['r2']:.2f} vs {reg_best['r2']:.2f}) but predicts new "
     f"sales worse ({money(m_full['looMae'])} error): a textbook case of over-fitting." if m_full is not reg_best and
     m_full["looMae"] > reg_best["looMae"] else ""))
findings.append(
    "<b>Dealer cost is not used as a predictor</b>, on purpose: once the cost is known, profit is simple arithmetic "
    "(sale price minus cost). The model estimates profit when the cost is not yet known; enter a cost in the calculator "
    "to see the exact figure next to the prediction.")
lines_ok = [v for v in low_by_line.values() if v["results"][1]["auc"] >= 0.7]
lines_bad = [v for v in low_by_line.values() if v["results"][1]["auc"] < 0.6]
lf = low_by_line[f"{DEFAULT_LINE:g}"]
lr = lf["results"][1]
findings.append(
    f"<b>Flagging low-margin deals works; splitting average deals does not.</b> Whether a deal will end up below "
    f"{DEFAULT_LINE:g}% margin can be predicted from list price, discount, type and make: logistic regression ranks deals "
    f"with an AUC of {lr['auc']:.2f} (0.5 = guessing, 1.0 = perfect) and is right {lr['acc']:.0%} of the time vs "
    f"{lf['results'][0]['acc']:.0%} for always guessing." +
    (" It also works for " + ", ".join(f"{v['line']:g}% (AUC {v['results'][1]['auc']:.2f})" for v in lines_ok
                                      if v["line"] != DEFAULT_LINE) + "." if len(lines_ok) > 1 else "") +
    (" But it fails for " + ", ".join(f"{v['line']:g}% (AUC {v['results'][1]['auc']:.2f})" for v in lines_bad) +
     ": discounts drive the low-margin tail, not the difference between ordinary and good deals." if lines_bad else "") +
    " All margin lines are shown side by side in the evaluation section.")
pb, pt = pay_results
findings.append(
    f"<b>Payment method cannot be predicted</b> from this data: the decision tree was right {pt['acc']:.0%} of the time, "
    f"versus {pb['acc']:.0%} for always guessing {esc(pay_classes[pay_major])}. This matches the diagnostic finding that "
    f"payment method is not linked to the other columns. A model that fails to beat the baseline is still a useful answer."
    if pt["acc"] <= pb["acc"] + 0.05 else
    f"<b>Payment method:</b> the decision tree was right {pt['acc']:.0%} of the time vs {pb['acc']:.0%} for the baseline.")
findings.append(
    "<b>The Monte Carlo simulator and salesperson projections</b> turn these patterns into probabilities, such as the "
    "chance of reaching a monthly or year-end target. Results vary slightly between runs because they are random draws.")

# ----------------------------------------------------------------------------
# 8. DATA FOR THE BROWSER
# ----------------------------------------------------------------------------
year_start = pd.Timestamp(year=max_date.year, month=1, day=1)
ytd_days = (max_date - year_start).days + 1
year_days = 366 if year_start.is_leap_year else 365
catalog = {}
for v, g in df.groupby("vehicle"):
    catalog[v] = {"make": g["make"].iloc[0], "model": g["model"].iloc[0],
                  "New": g.loc[g["type"] == "New", "list"].mean() if (g["type"] == "New").any() else None,
                  "Used": g.loc[g["type"] == "Used", "list"].mean() if (g["type"] == "Used").any() else None}

records = [{"id": r.id, "date": r.date.strftime("%Y-%m-%d"), "ym": int(r.ym), "person": r.person, "make": r.make,
            "model": r.model, "vehicle": r.vehicle, "type": r.type, "pay": r.pay, "cost": r.cost, "list": r.list,
            "disc": r.disc, "sale": r.sale, "profit": r.profit, "margin": r.margin, "discPct": r.discPct}
           for r in df.itertuples()]

payload = clean({
    "meta": {"n": n, "minDate": df["date"].min().strftime("%d %b %Y"), "maxDate": max_date.strftime("%d %b %Y"),
             "ytdDays": ytd_days, "remDays": year_days - ytd_days, "year": int(max_date.year),
             "listMin": df["list"].min(), "listMax": df["list"].max(),
             "discMin": df["discPct"].min(), "discMax": df["discPct"].max(),
             "fullYms": [p.year * 100 + p.month for p in full_periods],
             "spikeYm": (full_periods[spike_idx].year * 100 + full_periods[spike_idx].month) if spike_idx is not None else None,
             "spikeLabel": labels_full[spike_idx] if spike_idx is not None else None,
             "treeDepth": TREE_DEPTH, "minLeaf": MIN_LEAF},
    "findings": findings,
    "fc": {"labels": labels, "labelsFull": labels_full, "fcLabels": fc_labels, "fcLabelsFull": fc_labels_full,
           "minTrain": MIN_TRAIN, "spikeIdx": spike_idx, "partial": partial_info, "methodNames": METHOD_NAMES,
           "series": {k: {"actual": series[k], "adjusted": adjusted[k]} for k in METRICS},
           "results": fc_results, "best": fc_best},
    "reg": {"models": [{k: m[k] for k in ("key", "name", "terms", "colNames", "k", "beta", "V", "s", "dof", "r2",
                                          "adjR2", "looPred", "looMae", "looRmse", "coverage", "se", "p", "lo", "hi",
                                          "t80", "t95")} for m in reg_models],
            "best": reg_best["key"]},
    "low": {"terms": LOGIT_TERMS, "lines": [f"{v:g}" for v in LOW_LINES], "default": f"{DEFAULT_LINE:g}", "byLine": low_by_line},
    "pay": {"classes": pay_classes, "results": pay_results, "rules": pay_tree_rules},
    "catalog": catalog,
})
records_json = json.dumps(clean(records), separators=(",", ":")).replace("</", "<\\/")
payload_json = json.dumps(payload, separators=(",", ":")).replace("</", "<\\/")

# ----------------------------------------------------------------------------
# 9. THE REPORT PAGE (HTML + CSS + JavaScript)
# ----------------------------------------------------------------------------
PAGE = r"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Car Dealer Sales - Predictive Analysis</title>
<style>
  :root { --ink:#1f2937; --mute:#6b7280; --brand:#1f3864; --accent:#2563eb; --line:#e5e7eb; }
  * { box-sizing: border-box; }
  body { font-family: -apple-system, "Segoe UI", Roboto, Arial, sans-serif; margin:0; background:#f3f5f9; color:var(--ink); line-height:1.45; }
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
  .card { background:#fff; border-radius:10px; padding:14px 16px; box-shadow:0 1px 3px rgba(0,0,0,.08); min-width:0; margin-bottom:18px; }
  .grid { display:grid; grid-template-columns:repeat(auto-fit,minmax(480px,1fr)); gap:18px; }
  .grid .card { margin-bottom:0; }
  .controls { display:flex; flex-wrap:wrap; gap:8px 16px; align-items:center; margin:4px 0 10px; font-size:13px; color:var(--mute); }
  .controls label { display:inline-flex; gap:5px; align-items:center; }
  select, button.btn, input[type=number] { font:inherit; font-size:13px; padding:4px 8px; border:1px solid #cbd5e1; border-radius:6px; background:#fff; color:var(--ink); }
  input[type=number] { width:120px; }
  button.btn { cursor:pointer; }
  button.btn:hover { border-color:var(--accent); color:var(--accent); }
  input[type=range] { vertical-align:middle; width:180px; }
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
  ul.findings { background:#fff; border-radius:10px; padding:14px 18px 6px 36px; box-shadow:0 1px 3px rgba(0,0,0,.08); margin:0; }
  ul.findings li { margin-bottom:10px; }
  .form { display:grid; grid-template-columns:repeat(auto-fit,minmax(200px,1fr)); gap:10px 18px; margin:6px 0 12px; }
  .form label { display:block; font-size:12px; font-weight:600; color:var(--mute); text-transform:uppercase; letter-spacing:.04em; margin-bottom:4px; }
  .form select, .form input[type=number] { width:100%; }
  ul.rules { margin:4px 0 10px; padding-left:20px; font-size:13.5px; }
  ul.rules li { margin-bottom:5px; }
  #tip { position:fixed; display:none; pointer-events:none; z-index:50; background:#111827; color:#fff; font-size:12.5px; padding:7px 10px;
         border-radius:6px; max-width:300px; box-shadow:0 4px 12px rgba(0,0,0,.25); }
  dl { margin:0; } dt { font-weight:600; margin-top:8px; } dd { margin:0; color:#4b5563; font-size:14px; }
</style>
</head>
<body>
<header>
  <h1>Car Dealer Sales - Predictive Analysis</h1>
  <p id="sub"></p>
  <nav><a href="#findings">Findings</a><a href="#forecast">Forecast</a><a href="#montecarlo">Monte Carlo</a>
       <a href="#people">Salesperson projections</a><a href="#deal">Deal calculator</a><a href="#evaluation">Model evaluation</a>
       <a href="#notes">How to read this</a></nav>
</header>
<main>
  <section id="findings">
    <h2>Key predictive findings</h2>
    <ul class="findings" id="findings-list"></ul>
    <p class="note" style="margin-top:8px">Written automatically from the results below. Every accuracy figure is measured on
      data the model did <b>not</b> see while it was being built.</p>
  </section>

  <section id="forecast">
    <h2>1. Sales forecast</h2>
    <div class="card">
      <h4>Monthly forecast with uncertainty ranges</h4>
      <div class="controls">
        <label>Metric <select id="fc-met"></select></label>
        <label>Method <select id="fc-method"></select></label>
        <label id="fc-spike-wrap">Unusual month <select id="fc-spike"></select></label>
        <label><input type="checkbox" id="fc-bt" checked> Show backtest forecasts</label>
      </div>
      <p class="note">Shaded bands are approximate 80% (darker) and 95% (lighter) ranges, based on how far off the method was in the
        backtest; they widen further ahead. Orange points are the backtest: what the method would have forecast for each month
        using only the months before it.</p>
      <div id="fc-chart" class="chart"></div>
      <div id="fc-summary" class="callout"></div>
    </div>
    <div class="grid">
      <div class="card">
        <h4>Which method forecasts best? (backtest)</h4>
        <p class="note" id="fc-bt-note"></p>
        <div id="fc-methods"></div>
      </div>
      <div class="card">
        <h4>Forecast for the coming months</h4>
        <div id="fc-table"></div>
      </div>
    </div>
  </section>

  <section id="montecarlo">
    <h2>2. Monte Carlo simulator: what could next month look like?</h2>
    <div class="card">
      <p class="note">Each simulated month draws a number of cars sold, then a price (or profit) for each car from past sales. Repeating
        this thousands of times shows the spread of likely outcomes and the chance of hitting a target.</p>
      <div class="controls">
        <label>Simulate <select id="mc-met"></select></label>
        <label>Cars sold per month <select id="mc-units"></select></label>
        <label id="mc-spike-wrap"><input type="checkbox" id="mc-spike" checked> <span id="mc-spike-label"></span></label>
        <label>Simulations <select id="mc-n"></select></label>
        <label>Target <input type="number" id="mc-target" step="1000" min="0"></label>
        <button class="btn" id="mc-run" type="button">Run again (new random draws)</button>
      </div>
      <div id="mc-kpis" class="kpis"></div>
      <div id="mc-chart" class="chart"></div>
      <div id="mc-text" class="callout"></div>
    </div>
  </section>

  <section id="people">
    <h2>3. Salesperson year-end projections</h2>
    <div class="card">
      <p class="note" id="sp-note"></p>
      <div class="controls">
        <label>Year-end revenue target per person <input type="number" id="sp-target" step="10000" min="0"></label>
        <label>Simulations <select id="sp-n"></select></label>
        <button class="btn" id="sp-run" type="button">Run again</button>
      </div>
      <div id="sp-chart" class="chart"></div>
      <div id="sp-table"></div>
    </div>
  </section>

  <section id="deal">
    <h2>4. Deal calculator</h2>
    <div class="card">
      <p class="note">Describe a deal and the model predicts its gross profit and margin, with a range. Change the discount to see
        how profit responds. Dealer cost is optional: if you know it, the exact profit is shown next to the prediction.</p>
      <div class="form">
        <div><label>Vehicle</label><select id="dc-vehicle"></select></div>
        <div><label>Type</label><select id="dc-type"></select></div>
        <div><label>Payment</label><select id="dc-pay"></select></div>
        <div><label>Salesperson</label><select id="dc-person"></select></div>
        <div><label>List price ($)</label><input type="number" id="dc-list" step="100" min="0"></div>
        <div><label>Discount: <span id="dc-disc-out"></span></label><input type="range" id="dc-disc" min="0" max="10" step="0.1" value="3" style="width:100%"></div>
        <div><label>Dealer cost ($, optional)</label><input type="number" id="dc-cost" step="100" min="0" placeholder="leave blank"></div>
        <div><label>Prediction model</label><select id="dc-model"></select></div>
        <div><label>Low-margin line</label><select id="dc-line"></select></div>
      </div>
      <div id="dc-warn"></div>
      <div id="dc-kpis" class="kpis"></div>
      <div class="grid">
        <div class="card" style="box-shadow:none;border:1px solid var(--line)">
          <h4>Predicted profit at different discounts</h4>
          <p class="note" id="dc-curve-note"></p>
          <div id="dc-chart" class="chart"></div>
        </div>
        <div class="card" style="box-shadow:none;border:1px solid var(--line)">
          <h4>Similar past deals</h4>
          <p class="note" id="dc-comp-note"></p>
          <div id="dc-comp"></div>
        </div>
      </div>
    </div>
  </section>

  <section id="evaluation">
    <h2>5. Model evaluation: how good are the predictions?</h2>
    <p class="note">Leave-one-out cross-validation: each sale is predicted by a model built on the other sales, so every score below is
      for sales the model had not seen. Each model is compared with a simple baseline; a model that cannot beat it adds nothing.</p>
    <h3>Predicting gross profit (regression)</h3>
    <div id="ev-reg"></div>
    <div class="grid">
      <div class="card">
        <h4>Predicted (on unseen sales) vs actual profit</h4>
        <div class="controls"><label>Model <select id="ev-model"></select></label></div>
        <p class="note">Points on the dashed line are perfect predictions.</p>
        <div id="ev-chart" class="chart"></div>
      </div>
      <div class="card">
        <h4>Model coefficients</h4>
        <p class="note">Change in predicted profit ($) for a one-unit change in each predictor, holding the others constant.</p>
        <div id="ev-coef"></div>
      </div>
    </div>
    <h3>Flagging low-margin deals</h3>
    <p class="note">Can we tell in advance that a deal will end up below a given margin? The table compares several margin lines; pick one
      to see its details. AUC measures how well the model ranks deals from most to least likely to be low margin.</p>
    <div id="ev-lines"></div>
    <div class="controls"><label>Margin line <select id="ev-line"></select></label></div>
    <div id="ev-hi"></div>
    <div class="grid">
      <div class="card"><h4 id="ev-cm-h"></h4><div id="ev-cm"></div>
        <h4 style="margin-top:12px">Logistic regression: odds multipliers</h4>
        <p class="note">Above 1 raises the odds of a low-margin deal, below 1 lowers them. The model is slightly shrunk (ridge
          penalty) to stay stable with few sales.</p><div id="ev-odds"></div></div>
      <div class="card"><h4>Decision-tree rules (built on all sales)</h4>
        <p class="note">Read each line as IF ... THEN. Small leaves are unreliable.</p><ul class="rules" id="ev-hi-rules"></ul></div>
    </div>
    <h3>Predicting payment method</h3>
    <div id="ev-pay"></div>
    <div class="card"><h4>Decision-tree rules for payment method</h4><ul class="rules" id="ev-pay-rules"></ul></div>
  </section>

  <section id="notes">
    <h2>How to read this report</h2>
    <div class="card"><dl>
      <dt>Predictive vs diagnostic</dt><dd>Diagnostic analysis explains why something happened; predictive analysis uses those patterns to estimate what has not happened yet, and must be judged on data it has not seen.</dd>
      <dt>Backtest</dt><dd>Pretend it is the end of an earlier month, forecast the next month using only data up to then, and compare with what really happened. Repeat for every month.</dd>
      <dt>Naive forecast</dt><dd>"Next month will be the same as this month." Any method worth using should beat it.</dd>
      <dt>Moving average, exponential smoothing, Holt</dt><dd>Moving average: average of the last few months. Exponential smoothing: a weighted average where recent months count more. Holt: exponential smoothing that also follows a trend.</dd>
      <dt>MAE and RMSE</dt><dd>Mean absolute error: how far off the predictions were on average, in the original units. RMSE punishes big misses more.</dd>
      <dt>Bias</dt><dd>Average of actual minus forecast. Positive = the method tends to under-forecast; negative = over-forecast.</dd>
      <dt>80% / 95% range</dt><dd>The range the outcome should fall in about 80% / 95% of the time if the future behaves like the past. Real ranges can be wider.</dd>
      <dt>Monte Carlo simulation</dt><dd>Generate thousands of possible outcomes by random sampling from past behaviour, then count how often each outcome happens.</dd>
      <dt>Poisson vs resampling past months</dt><dd>Poisson assumes sales arrive randomly at a steady average rate. Resampling uses the actual monthly counts, which captures busy and quiet months but can never produce a month outside what has been seen.</dd>
      <dt>Leave-one-out cross-validation</dt><dd>Build the model on all sales except one, predict that one, and repeat for every sale. Gives an honest estimate of accuracy on new data.</dd>
      <dt>Over-fitting</dt><dd>A model with many predictors can fit past data closely yet predict new data worse. Compare R&sup2; (fit to known data) with the cross-validated error.</dd>
      <dt>Prediction interval coverage</dt><dd>The share of held-out sales whose real value fell inside the model's 95% range. Close to 95% means the ranges are honest.</dd>
      <dt>Logistic regression and decision tree</dt><dd>Two ways to predict a category. Logistic regression gives a probability from a weighted sum; a decision tree gives readable IF-THEN rules.</dd>
      <dt>Accuracy, sensitivity, specificity, AUC</dt><dd>Accuracy: share predicted correctly. Sensitivity: share of low-margin deals caught. Specificity: share of other deals correctly left alone. When low-margin deals are rare, always guessing "fine" already scores high accuracy, so look at sensitivity and AUC too. AUC: how well the model ranks deals, from 0.5 (guessing) to 1.0 (perfect).</dd>
      <dt>Extrapolation</dt><dd>Predicting outside the range of past data (for example a discount larger than any seen). The model has no evidence there, so treat such predictions with caution.</dd>
      <dt>Limits</dt><dd>Sixty fictional sales over less than a year. There is no data on lost deals, customers, stock levels or marketing, so the models cannot capture those effects.</dd>
    </dl></div>
  </section>
</main>
<div id="tip"></div>

<script>
"use strict";
const DATA = __RECORDS_JSON__;
const P = __PAYLOAD_JSON__;
const META = P.meta, FC = P.fc, REG = P.reg;
const PALETTE = ["#2563eb","#f97316","#10b981","#a855f7","#ef4444","#06b6d4","#eab308","#ec4899"];

/* ------------------------------------------------------------------ helpers */
const $ = id => document.getElementById(id);
const val = id => $(id).value;
const chk = id => $(id).checked;
const esc = s => String(s).replace(/[&<>"']/g, c => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
const short = (s, n) => { s = String(s); n = n || 14; return s.length > n ? s.slice(0, n - 1) + "…" : s; };
const sum = a => { let s = 0; for (const v of a) s += v; return s; };
const mean = a => a.length ? sum(a) / a.length : NaN;
const minOf = a => { let m = Infinity; for (const v of a) if (v < m) m = v; return m; };
const maxOf = a => { let m = -Infinity; for (const v of a) if (v > m) m = v; return m; };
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
const fmtUnits = v => Number.isFinite(v) ? String(+v.toFixed(1)) : "-";
const fmtPct0 = v => Number.isFinite(v) ? Math.round(v * 100) + "%" : "-";
const FMET = {
  sale:   {label:"Revenue",      fmt:fmtMoneyShort, full:fmtMoney, sfull:fmtSMoney},
  units:  {label:"Units sold",   fmt:fmtUnits,      full:fmtUnits, sfull:v => fmtSigned(v, 1)},
  profit: {label:"Gross profit", fmt:fmtMoneyShort, full:fmtMoney, sfull:fmtSMoney}
};
function fillSelect(id, opts, def) { const s = $(id); s.innerHTML = opts.map(o => '<option value="' + esc(o[0]) + '">' + esc(o[1]) + "</option>").join(""); if (def !== undefined) s.value = def; }
function safe(name, fn) { try { fn(); } catch (e) { console.error(name, e); const el = document.createElement("p"); el.className = "note"; el.textContent = "Could not draw " + name + ": " + e.message; document.querySelector("main").appendChild(el); } }
function tbl(headers, rows, keyFirst) {
  const cell = c => (c && typeof c === "object" && "html" in c) ? c.html : esc(c);
  return '<div class="table-wrap"><table><thead><tr>' + headers.map(h => "<th>" + esc(h) + "</th>").join("") + "</tr></thead><tbody>" +
    rows.map(r => "<tr" + (keyFirst && keyFirst.has(r[0]) ? ' class="key"' : "") + ">" + r.map(c => "<td>" + cell(c) + "</td>").join("") + "</tr>").join("") + "</tbody></table></div>";
}
const kpiHTML = items => items.map(k => '<div class="kpi' + (k[3] ? " hl" : "") + '"><span>' + k[0] + "</span><b>" + k[1] + "</b><small>" + (k[2] || "") + "</small></div>").join("");
const badge = (text, kind) => ({html: '<span class="badge ' + kind + '">' + esc(text) + "</span>"});

/* random numbers (seeded so a run can be repeated) */
function rng(seed) { let a = seed >>> 0; return () => { a = (a + 0x6D2B79F5) | 0; let t = Math.imul(a ^ (a >>> 15), 1 | a); t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t; return ((t ^ (t >>> 14)) >>> 0) / 4294967296; }; }
function poisson(lam, r) { if (lam <= 0) return 0; const L = Math.exp(-lam); let k = 0, p = 1; do { k++; p *= r(); } while (p > L); return k - 1; }
function quantileSorted(s, p) { const n = s.length; if (!n) return NaN; const h = (n - 1) * p, lo = Math.floor(h), hi = Math.ceil(h); return s[lo] + (h - lo) * (s[hi] - s[lo]); }

/* tooltip + svg */
const tip = $("tip");
function moveTip(ev) { const pad = 14; let x = ev.clientX + pad, y = ev.clientY + pad; const w = tip.offsetWidth, h = tip.offsetHeight;
  if (x + w > innerWidth - 8) x = ev.clientX - w - pad; if (y + h > innerHeight - 8) y = ev.clientY - h - pad;
  tip.style.left = Math.max(4, x) + "px"; tip.style.top = Math.max(4, y) + "px"; }
function hover(node, htmlFn) { node.addEventListener("mouseenter", e => { tip.innerHTML = htmlFn(); tip.style.display = "block"; moveTip(e); });
  node.addEventListener("mousemove", moveTip); node.addEventListener("mouseleave", () => { tip.style.display = "none"; }); }
const NS = "http://www.w3.org/2000/svg";
function S(tag, attrs, parent) { const e = document.createElementNS(NS, tag); for (const k in attrs) if (attrs[k] != null) e.setAttribute(k, attrs[k]); if (parent) parent.appendChild(e); return e; }
function T(parent, x, y, text, attrs) { const t = S("text", Object.assign({x:x, y:y}, attrs || {}), parent); t.textContent = text; return t; }
function canvas(id, height) { tip.style.display = "none"; const box = $(id); box.innerHTML = ""; const W = Math.max(320, box.clientWidth || 600), H = height || 360;
  const svg = S("svg", {width:W, height:H, viewBox:"0 0 " + W + " " + H}, box); return {box:box, svg:svg, W:W, H:H}; }
function emptyMsg(c, text) { T(c.svg, c.W / 2, c.H / 2, text || "No data", {"text-anchor":"middle", fill:"#6b7280"}); }
const lin = (d0, d1, r0, r1) => v => d1 === d0 ? (r0 + r1) / 2 : r0 + (v - d0) / (d1 - d0) * (r1 - r0);
function niceTicks(min, max, count) { count = count || 5;
  if (min === max) { if (min === 0) max = 1; else { const d = Math.abs(min) * 0.1; min -= d; max += d; } }
  const raw = (max - min) / count, mag = Math.pow(10, Math.floor(Math.log10(raw))), norm = raw / mag;
  const step = (norm < 1.5 ? 1 : norm < 3 ? 2 : norm < 7 ? 5 : 10) * mag;
  const lo = Math.floor(min / step + 1e-9) * step, hi = Math.ceil(max / step - 1e-9) * step, ticks = [];
  for (let i = 0; ; i++) { const v = lo + i * step; if (v > hi + step * 1e-9) break; ticks.push(+v.toFixed(10)); }
  return {ticks:ticks, lo:lo, hi:hi}; }
const GRID = "#e5e7eb", AXIS = "#9ca3af", TXT = "#6b7280";
function yAxis(c, m, sc, ticks, fmt, label) { ticks.forEach(t => { const y = sc(t); S("line", {x1:m.l, x2:c.W - m.r, y1:y, y2:y, stroke:GRID}, c.svg);
  T(c.svg, m.l - 8, y + 4, fmt(t), {"text-anchor":"end", "font-size":11, fill:TXT}); });
  if (label) { const cy = (m.t + c.H - m.b) / 2; T(c.svg, 13, cy, label, {transform:"rotate(-90 13 " + cy + ")", "text-anchor":"middle", "font-size":11, fill:TXT}); } }
function xAxisLine(c, m) { S("line", {x1:m.l, x2:c.W - m.r, y1:c.H - m.b, y2:c.H - m.b, stroke:AXIS}, c.svg); }
function xLabel(c, x, y, text, rot, maxLen) { T(c.svg, x, y, short(text, maxLen || 16), {"text-anchor": rot ? "end" : "middle", "font-size":11, fill:"#374151",
  transform: rot ? "rotate(-35 " + x + " " + y + ")" : null}); }
function legend(c, items, x, y) { let cx = x; items.forEach(it => {
  if (it.line) S("line", {x1:cx, x2:cx + 14, y1:y - 4, y2:y - 4, stroke:it.color, "stroke-width":2.5, "stroke-dasharray":it.dash || null}, c.svg);
  else if (it.sq) S("rect", {x:cx + 1, y:y - 9, width:10, height:10, fill:it.color}, c.svg);
  else if (it.tri) S("path", {d:"M" + (cx + 6) + "," + (y - 11) + " L" + (cx + 12) + "," + (y + 0) + " L" + cx + "," + (y + 0) + " Z", fill:"#fff", stroke:it.color, "stroke-width":2}, c.svg);
  else if (it.dot) S("circle", {cx:cx + 6, cy:y - 4, r:4.5, fill:it.hollow ? "#fff" : it.color, stroke:it.color, "stroke-width":2}, c.svg);
  else S("rect", {x:cx, y:y - 10, width:13, height:11, fill:it.color, "fill-opacity":it.op || 1, rx:2}, c.svg);
  T(c.svg, cx + 18, y, it.label, {"font-size":11.5, fill:"#374151"}); cx += 18 + it.label.length * 6.3 + 14; }); }

/* ------------------------------------------------------------------ findings */
function renderFindings() {
  $("sub").textContent = META.n + " sales, " + META.minDate + " to " + META.maxDate + ". Every chart and table responds to its controls.";
  $("findings-list").innerHTML = P.findings.map(f => "<li>" + f + "</li>").join("");
}

/* ------------------------------------------------------------------ 1. forecast */
function fcState() {
  const met = val("fc-met"), adj = val("fc-spike"), res = FC.results[met][adj], best = FC.best[met][adj];
  let m = val("fc-method"); if (m === "auto") m = best;
  return {met, adj, res, best, m, R: res[m], MM: FMET[met]};
}
function drawForecast() {
  const s = fcState(), R = s.R, MM = s.MM, c = canvas("fc-chart", 420), showBt = chk("fc-bt");
  const act = FC.series[s.met].actual, adjv = FC.series[s.met].adjusted, nA = act.length, nF = FC.fcLabels.length, nT = nA + nF;
  const labels = FC.labels.concat(FC.fcLabels);
  const vals = act.concat(R.hi95, R.lo95, R.fc);
  if (showBt) vals.push(...R.bt);
  if (FC.partial) vals.push(FC.partial.toDate[s.met], FC.partial.runRate[s.met]);
  const nt = niceTicks(0, maxOf(vals)), m = {l:68, r:20, t:34, b:46};
  const y = lin(nt.lo, nt.hi, c.H - m.b, m.t), step = (c.W - m.l - m.r) / nT, x = i => m.l + step * (i + 0.5);
  S("rect", {x:m.l + step * nA, y:m.t, width:step * nF, height:c.H - m.b - m.t, fill:"#f1f5f9"}, c.svg);
  T(c.svg, m.l + step * (nA + nF / 2), m.t + 14, "Forecast", {"text-anchor":"middle", "font-size":12, fill:TXT, "font-weight":600});
  yAxis(c, m, y, nt.ticks, MM.fmt, MM.label);
  const start = [x(nA - 1), y(act[nA - 1])];
  const band = (hi, lo, op) => { const up = [start].concat(hi.map((v, i) => [x(nA + i), y(v)])); const dn = lo.map((v, i) => [x(nA + i), y(v)]).reverse();
    S("path", {d:"M" + up.concat(dn, [start]).map(p => p[0] + "," + p[1]).join(" L") + " Z", fill:PALETTE[0], "fill-opacity":op, stroke:"none"}, c.svg); };
  band(R.hi95, R.lo95, 0.10); band(R.hi80, R.lo80, 0.20);
  S("path", {d:act.map((v, i) => (i ? "L" : "M") + x(i) + "," + y(v)).join(" "), fill:"none", stroke:"#111827", "stroke-width":2.2}, c.svg);
  S("path", {d:"M" + start[0] + "," + start[1] + R.fc.map((v, i) => " L" + x(nA + i) + "," + y(v)).join(""), fill:"none", stroke:PALETTE[0], "stroke-width":2.4, "stroke-dasharray":"7 4"}, c.svg);
  if (showBt) {
    const i0 = FC.minTrain;
    S("path", {d:R.bt.map((v, i) => (i ? "L" : "M") + x(i0 + i) + "," + y(v)).join(" "), fill:"none", stroke:PALETTE[1], "stroke-width":1.5, "stroke-dasharray":"3 3"}, c.svg);
    R.bt.forEach((v, i) => { const d = S("circle", {cx:x(i0 + i), cy:y(v), r:4.5, fill:PALETTE[1], stroke:"#fff", "stroke-width":1}, c.svg);
      hover(d, () => "<b>Backtest: " + esc(FC.labelsFull[i0 + i]) + "</b><br>Forecast made a month earlier: " + MM.full(v) + "<br>Actual: " + MM.full(act[i0 + i]) + "<br>Error (actual - forecast): " + MM.sfull(act[i0 + i] - v)); });
  }
  act.forEach((v, i) => { const d = S("circle", {cx:x(i), cy:y(v), r:4.5, fill:"#111827"}, c.svg); hover(d, () => "<b>" + esc(FC.labelsFull[i]) + "</b><br>Actual " + MM.label.toLowerCase() + ": " + MM.full(v)); });
  if (s.adj === "adjust" && FC.spikeIdx !== null) { const i = FC.spikeIdx; const d = S("circle", {cx:x(i), cy:y(adjv[i]), r:5.5, fill:"#fff", stroke:PALETTE[1], "stroke-width":2.5}, c.svg);
    hover(d, () => "<b>" + esc(FC.labelsFull[i]) + " (adjusted)</b><br>Value used to train the forecast: " + MM.full(adjv[i]) + "<br>Actual: " + MM.full(act[i])); }
  R.fc.forEach((v, i) => { const d = S("circle", {cx:x(nA + i), cy:y(v), r:5, fill:"#fff", stroke:PALETTE[0], "stroke-width":2.5}, c.svg);
    hover(d, () => "<b>" + esc(FC.fcLabelsFull[i]) + " forecast</b><br>" + MM.full(v) + "<br>80% range: " + MM.full(R.lo80[i]) + " to " + MM.full(R.hi80[i]) + "<br>95% range: " + MM.full(R.lo95[i]) + " to " + MM.full(R.hi95[i])); });
  if (FC.partial) { const p = FC.partial, xi = x(nA);
    const a = S("rect", {x:xi - 5, y:y(p.toDate[s.met]) - 5, width:10, height:10, fill:"#64748b"}, c.svg);
    hover(a, () => "<b>" + esc(p.labelFull) + " so far</b><br>" + MM.full(p.toDate[s.met]) + " in the first " + p.days + " of " + p.dim + " days");
    const b = S("path", {d:"M" + xi + "," + (y(p.runRate[s.met]) - 7) + " L" + (xi + 7) + "," + (y(p.runRate[s.met]) + 5) + " L" + (xi - 7) + "," + (y(p.runRate[s.met]) + 5) + " Z", fill:"#fff", stroke:"#64748b", "stroke-width":2}, c.svg);
    hover(b, () => "<b>" + esc(p.labelFull) + " run rate</b><br>" + MM.full(p.runRate[s.met]) + " if the rest of the month continues at the same pace"); }
  const rot = step < 52;
  labels.forEach((l, i) => xLabel(c, x(i), c.H - m.b + 16, l, rot));
  xAxisLine(c, m);
  const items = [{label:"Actual", color:"#111827", line:true}, {label:"Forecast", color:PALETTE[0], line:true, dash:"6 3"}, {label:"80% range", color:PALETTE[0], op:0.3}, {label:"95% range", color:PALETTE[0], op:0.12}];
  if (showBt) items.push({label:"Backtest", color:PALETTE[1], dot:true});
  if (FC.partial) items.push({label:FC.partial.label + " so far", color:"#64748b", sq:true}, {label:FC.partial.label + " run rate", color:"#64748b", tri:true});
  legend(c, items, m.l, 16);
}
function renderForecastText() {
  const s = fcState(), R = s.R, MM = s.MM, naive = s.res.naive, i = FC.partial ? 1 : 0;
  let h = "Using <b>" + esc(FC.methodNames[s.m]) + "</b>" + (s.m === s.best ? " (the most accurate method in the backtest)" : "") + ", " + MM.label.toLowerCase() +
    " for <b>" + esc(FC.fcLabelsFull[i]) + "</b> is forecast at <b>" + MM.full(R.fc[i]) + "</b>, with an 80% range of " + MM.full(R.lo80[i]) + " to " + MM.full(R.hi80[i]) + ".";
  h += "<br>In the backtest this method was off by " + MM.full(R.mae) + " a month on average" + (s.m !== "naive" ? ", versus " + MM.full(naive.mae) + " for the naive forecast (" + fmtSigned((R.mae / naive.mae - 1) * 100, 0) + "%)." : ".");
  if (FC.partial) { const p = FC.partial; h += "<br>" + esc(p.labelFull) + " so far: " + MM.full(p.toDate[s.met]) + " in " + p.days + " days, a run rate of " + MM.full(p.runRate[s.met]) +
    " against a forecast of " + MM.full(R.fc[0]) + (p.runRate[s.met] >= R.lo80[0] && p.runRate[s.met] <= R.hi80[0] ? " (inside the 80% range)." : " (outside the 80% range)."); }
  if (s.adj === "adjust") h += "<br>" + esc(FC.labelsFull[FC.spikeIdx]) + " was replaced by a typical month before forecasting.";
  $("fc-summary").innerHTML = h;
  $("fc-bt-note").textContent = "Each method forecast " + FC.labelsFull[FC.minTrain] + " to " + FC.labelsFull[FC.labels.length - 1] + " one month at a time, using only earlier months (" +
    (FC.labels.length - FC.minTrain) + " test months). Lower error is better. With so few test months the ranking is only a rough guide.";
  const sel = new Set([FC.methodNames[s.m]]);
  $("fc-methods").innerHTML = tbl(["Method", "Avg error (MAE)", "RMSE", "Bias", "vs naive", ""], Object.keys(FC.methodNames).map(k => { const r = s.res[k];
    return [FC.methodNames[k], MM.full(r.mae), MM.full(r.rmse), MM.sfull(r.bias), k === "naive" ? "-" : fmtSigned((r.mae / naive.mae - 1) * 100, 0) + "%", k === s.best ? badge("best", "good") : ""]; }), sel) +
    '<p class="note">Bias = average of (actual - forecast): positive means the method tends to forecast too low.</p>';
  $("fc-table").innerHTML = tbl(["Month", "Forecast", "80% range", "95% range"], R.fc.map((v, j) => [FC.fcLabelsFull[j] + (FC.partial && j === 0 ? " *" : ""), MM.full(v),
    MM.full(R.lo80[j]) + " to " + MM.full(R.hi80[j]), MM.full(R.lo95[j]) + " to " + MM.full(R.hi95[j])])) +
    (FC.partial ? '<p class="note">* ' + esc(FC.partial.labelFull) + " is partly known: " + MM.full(FC.partial.toDate[s.met]) + " in the first " + FC.partial.days + " days.</p>" : "") +
    '<p class="note">Ranges are approximate: they assume forecast errors are like the backtest errors and grow with the square root of the months ahead.</p>';
}
function renderForecast() { drawForecast(); renderForecastText(); }
function setupForecast() {
  fillSelect("fc-met", [["sale", "Revenue"], ["units", "Units sold"], ["profit", "Gross profit"]], "sale");
  const opts = [["keep", "Use the data as it is"]];
  if (FC.spikeIdx !== null) opts.push(["adjust", "Replace " + FC.labelsFull[FC.spikeIdx] + " with a typical month"]); else $("fc-spike-wrap").style.display = "none";
  fillSelect("fc-spike", opts, "keep");
  fillSelect("fc-method", [["auto", "Most accurate in backtest"]].concat(Object.keys(FC.methodNames).map(k => [k, FC.methodNames[k]])), "auto");
  ["fc-met", "fc-spike", "fc-method", "fc-bt"].forEach(id => $(id).addEventListener("input", () => safe("forecast", renderForecast)));
}

/* ------------------------------------------------------------------ 2. Monte Carlo */
let mcSeed = 12345;
function mcPool() {
  const incl = chk("mc-spike") || META.spikeYm === null;
  const yms = META.fullYms.filter(ym => incl || ym !== META.spikeYm);
  const units = yms.map(ym => DATA.filter(r => r.ym === ym).length);
  const sales = DATA.filter(r => yms.includes(r.ym));
  return {yms, units, sales};
}
function mcDefaultTarget() {
  const met = val("mc-met"), pool = mcPool();
  const avg = mean(pool.yms.map(ym => sum(DATA.filter(r => r.ym === ym).map(r => r[met]))));
  const stepv = met === "sale" ? 10000 : 1000;
  $("mc-target").value = Math.round(avg / stepv) * stepv;
}
function runMC() {
  const met = val("mc-met"), MM = FMET[met], model = val("mc-units"), nSim = +val("mc-n"), target = +val("mc-target"), pool = mcPool();
  const values = pool.sales.map(r => r[met]), lam = mean(pool.units), r = rng(mcSeed), sims = new Float64Array(nSim);
  for (let s = 0; s < nSim; s++) {
    const k = model === "poisson" ? poisson(lam, r) : pool.units[Math.floor(r() * pool.units.length)];
    let tot = 0; for (let j = 0; j < k; j++) tot += values[Math.floor(r() * values.length)];
    sims[s] = tot;
  }
  const sorted = Array.from(sims).sort((a, b) => a - b), hit = sorted.filter(v => v >= target).length / nSim;
  const p10 = quantileSorted(sorted, 0.1), p50 = quantileSorted(sorted, 0.5), p90 = quantileSorted(sorted, 0.9);
  $("mc-kpis").innerHTML = kpiHTML([["Chance of reaching target", fmtPct0(hit), "target " + MM.full(target), true], ["Median outcome", MM.full(p50), "half of months above, half below"],
    ["80% range", MM.full(p10) + " to " + MM.full(p90), "10th to 90th percentile"], ["Average", MM.full(mean(sorted)), "chance of a zero month: " + fmtPct0(sorted.filter(v => v === 0).length / nSim)]]);
  // histogram
  const c = canvas("mc-chart", 340), lo = sorted[0], hi = sorted[sorted.length - 1], xt = niceTicks(Math.min(lo, target), Math.max(hi, target), 7), bins = 30;
  const w = (xt.hi - xt.lo) / bins, counts = new Array(bins).fill(0);
  sorted.forEach(v => counts[Math.min(bins - 1, Math.max(0, Math.floor((v - xt.lo) / w)))]++);
  const shares = counts.map(k => k / nSim * 100), yt = niceTicks(0, maxOf(shares), 5), m = {l:56, r:16, t:20, b:46};
  const x = lin(xt.lo, xt.hi, m.l, c.W - m.r), y = lin(yt.lo, yt.hi, c.H - m.b, m.t);
  yAxis(c, m, y, yt.ticks, v => fmtN(v, 0) + "%", "Share of simulated months");
  xt.ticks.forEach(t => T(c.svg, x(t), c.H - m.b + 16, MM.fmt(t), {"text-anchor":"middle", "font-size":11, fill:TXT}));
  T(c.svg, (m.l + c.W - m.r) / 2, c.H - 8, "Simulated " + MM.label.toLowerCase() + " for one month", {"text-anchor":"middle", "font-size":11, fill:TXT});
  shares.forEach((sh, i) => { const a = xt.lo + i * w, b = a + w;
    const rect = S("rect", {x:x(a) + 0.5, y:y(sh), width:Math.max(1, x(b) - x(a) - 1), height:y(0) - y(sh), fill: a + w / 2 >= target ? PALETTE[2] : "#94a3b8"}, c.svg);
    hover(rect, () => "<b>" + MM.full(a) + " to " + MM.full(b) + "</b><br>" + fmtN(sh, 1) + "% of simulated months"); });
  S("line", {x1:x(target), x2:x(target), y1:m.t, y2:c.H - m.b, stroke:"#dc2626", "stroke-width":2, "stroke-dasharray":"6 4"}, c.svg);
  T(c.svg, x(target) + 6, m.t + 12, "Target", {"font-size":12, fill:"#dc2626", "font-weight":600});
  xAxisLine(c, m);
  const v = pool.units.reduce((a, u) => a + (u - lam) * (u - lam), 0) / Math.max(1, pool.units.length - 1);
  $("mc-text").innerHTML = "Out of " + nSim.toLocaleString("en-US") + " simulated months, <b>" + Math.round(hit * nSim).toLocaleString("en-US") + "</b> reached the target of " + MM.full(target) + ". " +
    "Based on " + pool.yms.length + " full months (" + fmtN(lam, 1) + " cars a month on average) and " + pool.sales.length + " past sales." +
    "<br>Past monthly sales have a variance of " + fmtN(v, 1) + " against a mean of " + fmtN(lam, 1) + ". " +
    (v > lam * 1.3 ? "Months vary more than a Poisson model assumes, so <b>resampling past months</b> gives the more realistic (wider) spread."
      : "That is close to what a Poisson model assumes, so both options give similar results.") +
    " The simulation assumes the future looks like the past: no seasonality, no change in prices or staff.";
}
function setupMC() {
  fillSelect("mc-met", [["sale", "Revenue"], ["profit", "Gross profit"]], "sale");
  fillSelect("mc-units", [["resample", "Resample past months"], ["poisson", "Poisson (steady average rate)"]], "resample");
  fillSelect("mc-n", [[1000, "1,000"], [5000, "5,000"], [20000, "20,000"]], 5000);
  if (META.spikeYm === null) $("mc-spike-wrap").style.display = "none"; else $("mc-spike-label").textContent = "Include " + META.spikeLabel;
  mcDefaultTarget();
  $("mc-met").addEventListener("input", () => { mcDefaultTarget(); safe("Monte Carlo", runMC); });
  $("mc-spike").addEventListener("input", () => { mcDefaultTarget(); safe("Monte Carlo", runMC); });
  ["mc-units", "mc-n", "mc-target"].forEach(id => $(id).addEventListener("input", () => safe("Monte Carlo", runMC)));
  $("mc-run").addEventListener("click", () => { mcSeed = (mcSeed * 1103515245 + 12345) >>> 0; safe("Monte Carlo", runMC); });
}

/* ------------------------------------------------------------------ 3. salesperson projections */
let spSeed = 777;
const PEOPLE = [...new Set(DATA.map(r => r.person))].sort();
function spBase() { return PEOPLE.map(p => { const rows = DATA.filter(r => r.person === p), vals = rows.map(r => r.sale);
  return {p, n:rows.length, ytd:sum(vals), vals, lam:rows.length / META.ytdDays * META.remDays}; }); }
function runSP() {
  const target = +val("sp-target"), nSim = +val("sp-n"), base = spBase(), r = rng(spSeed), team = new Float64Array(nSim);
  const res = base.map(b => { const sims = new Float64Array(nSim);
    for (let s = 0; s < nSim; s++) { const k = poisson(b.lam, r); let tot = b.ytd; for (let j = 0; j < k; j++) tot += b.vals[Math.floor(r() * b.vals.length)]; sims[s] = tot; team[s] += tot - b.ytd; }
    const so = Array.from(sims).sort((a, c) => a - c);
    return Object.assign({}, b, {p10:quantileSorted(so, 0.1), p50:quantileSorted(so, 0.5), p90:quantileSorted(so, 0.9), hit:so.filter(v => v >= target).length / nSim}); });
  const teamYtd = sum(base.map(b => b.ytd)), ts = Array.from(team).map(v => v + teamYtd).sort((a, c) => a - c);
  // chart
  const c = canvas("sp-chart", 360), m = {l:68, r:16, t:24, b:46}, top = Math.max(target, maxOf(res.map(q => q.p90)));
  const nt = niceTicks(0, top), y = lin(nt.lo, nt.hi, c.H - m.b, m.t), bw = (c.W - m.l - m.r) / res.length, barW = Math.min(bw * 0.45, 70);
  yAxis(c, m, y, nt.ticks, fmtMoneyShort, "Revenue for the year");
  res.forEach((q, i) => { const xc = m.l + bw * (i + 0.5);
    const bar = S("rect", {x:xc - barW / 2, y:y(q.ytd), width:barW, height:y(0) - y(q.ytd), fill:"#cbd5e1", rx:2}, c.svg);
    hover(bar, () => "<b>" + esc(q.p) + "</b><br>So far: " + fmtMoney(q.ytd) + " from " + q.n + " sales");
    S("line", {x1:xc, x2:xc, y1:y(q.p10), y2:y(q.p90), stroke:"#111827", "stroke-width":2}, c.svg);
    [q.p10, q.p90].forEach(v => S("line", {x1:xc - 8, x2:xc + 8, y1:y(v), y2:y(v), stroke:"#111827", "stroke-width":2}, c.svg));
    const d = S("circle", {cx:xc, cy:y(q.p50), r:6, fill:PALETTE[i % PALETTE.length], stroke:"#fff", "stroke-width":1.5}, c.svg);
    hover(d, () => "<b>" + esc(q.p) + "</b><br>Projected year-end (median): " + fmtMoney(q.p50) + "<br>80% range: " + fmtMoney(q.p10) + " to " + fmtMoney(q.p90) + "<br>Chance of reaching " + fmtMoney(target) + ": " + fmtPct0(q.hit));
    xLabel(c, xc, c.H - m.b + 16, q.p, false, 20); });
  S("line", {x1:m.l, x2:c.W - m.r, y1:y(target), y2:y(target), stroke:"#dc2626", "stroke-width":1.5, "stroke-dasharray":"6 4"}, c.svg);
  T(c.svg, c.W - m.r, y(target) - 5, "Target " + fmtMoneyShort(target), {"text-anchor":"end", "font-size":11, fill:"#dc2626"});
  xAxisLine(c, m);
  legend(c, [{label:"Revenue so far", color:"#cbd5e1"}, {label:"Projected year-end (median, 80% range)", color:"#111827", dot:true}], m.l, 14);
  $("sp-table").innerHTML = tbl(["Salesperson", "Sales so far", "Revenue so far", "Expected further sales", "Projected year-end (median)", "80% range", "Chance of reaching target"],
    res.map(q => [q.p, q.n, fmtMoney(q.ytd), fmtN(q.lam, 1), fmtMoney(q.p50), fmtMoney(q.p10) + " to " + fmtMoney(q.p90),
      q.ytd >= target ? badge("already reached", "good") : q.hit >= 0.7 ? badge(fmtPct0(q.hit), "good") : q.hit <= 0.3 ? badge(fmtPct0(q.hit), "warn") : fmtPct0(q.hit)])
    .concat([["Whole team", sum(base.map(b => b.n)), fmtMoney(teamYtd), fmtN(sum(base.map(b => b.lam)), 1), fmtMoney(quantileSorted(ts, 0.5)), fmtMoney(quantileSorted(ts, 0.1)) + " to " + fmtMoney(quantileSorted(ts, 0.9)), "-"]]),
    new Set(["Whole team"])) +
    '<p class="note">Each person keeps selling at their own pace so far (sales per day), with each future sale drawn from their own past sales. People with few sales get less reliable projections.</p>';
}
function setupSP() {
  $("sp-note").innerHTML = "The year so far covers " + META.ytdDays + " days (to " + esc(META.maxDate) + "), leaving <b>" + META.remDays + " days</b> in " + META.year +
    ". For each salesperson the simulator draws how many more cars they sell in that time and what each one sells for, then adds that to what they have already sold.";
  fillSelect("sp-n", [[1000, "1,000"], [5000, "5,000"], [20000, "20,000"]], 5000);
  const avg = mean(spBase().map(b => b.ytd + b.lam * mean(b.vals)));
  $("sp-target").value = Math.round(avg / 50000) * 50000;
  ["sp-target", "sp-n"].forEach(id => $(id).addEventListener("input", () => safe("projections", runSP)));
  $("sp-run").addEventListener("click", () => { spSeed = (spSeed * 1103515245 + 12345) >>> 0; safe("projections", runSP); });
}

/* ------------------------------------------------------------------ 4. deal calculator */
function xVec(terms, inp) { const x = [1]; terms.forEach(t => { if (t.kind === "num") x.push(inp[t.key] / t.scale); else t.levels.forEach(l => x.push(inp[t.key] === l ? 1 : 0)); }); return x; }
function regPredict(M, inp) {
  const x = xVec(M.terms, inp); let yhat = 0, q = 0;
  for (let i = 0; i < x.length; i++) { yhat += x[i] * M.beta[i]; for (let j = 0; j < x.length; j++) q += x[i] * M.V[i][j] * x[j]; }
  const se = M.s * Math.sqrt(1 + q);
  return {yhat, lo80:yhat - M.t80 * se, hi80:yhat + M.t80 * se, lo95:yhat - M.t95 * se, hi95:yhat + M.t95 * se};
}
const lineData = () => P.low.byLine[val("dc-line")];
function lowProb(inp, L) { const x = [1];
  P.low.terms.forEach(t => { if (t.kind === "num") { const st = L.stdz[t.key]; x.push((inp[t.key] - st[0]) / st[1]); } else t.levels.forEach(l => x.push(inp[t.key] === l ? 1 : 0)); });
  let z = 0; x.forEach((v, i) => z += v * L.beta[i]); return 1 / (1 + Math.exp(-z)); }
function dealInputs() { const v = P.catalog[val("dc-vehicle")];
  return {vehicle:val("dc-vehicle"), make:v.make, type:val("dc-type"), pay:val("dc-pay"), person:val("dc-person"), list:+val("dc-list"), discPct:+val("dc-disc")}; }
function dealDefaultPrice() { const v = P.catalog[val("dc-vehicle")], t = val("dc-type");
  let p = v[t]; if (p === null || p === undefined) p = t === "Used" ? (v.New || v.Used) * 0.7 : (v.Used || v.New) / 0.7;
  $("dc-list").value = Math.round(p / 100) * 100; }
function renderDeal() {
  const inp = dealInputs(), M = REG.models.find(m => m.key === val("dc-model"));
  $("dc-disc-out").textContent = fmtN(inp.discPct, 1) + "% of list";
  if (!(inp.list > 0)) { $("dc-kpis").innerHTML = ""; $("dc-warn").innerHTML = '<div class="callout warn">Enter a list price above zero.</div>'; return; }
  const sale = inp.list * (1 - inp.discPct / 100), pr = regPredict(M, inp), mg = v => v / sale * 100;
  const cost = parseFloat(val("dc-cost")), hasCost = Number.isFinite(cost) && cost > 0, L = lineData(), prob = lowProb(inp, L);
  const logitRes = L.results[1], trust = logitRes.auc >= 0.7 ? "AUC " + fmtN(logitRes.auc, 2) + ": usable" : "AUC " + fmtN(logitRes.auc, 2) + ": no better than guessing, ignore";
  const items = [["Sale price", fmtMoney(sale), "after a " + fmtMoney(inp.list - sale) + " discount"],
    ["Predicted gross profit", fmtMoney(pr.yhat), "80% range " + fmtMoney(pr.lo80) + " to " + fmtMoney(pr.hi80), true],
    ["Predicted margin", fmtN(mg(pr.yhat), 1) + "%", "80% range " + fmtN(mg(pr.lo80), 1) + "% to " + fmtN(mg(pr.hi80), 1) + "%"],
    ["Risk margin ends below " + L.line + "%", fmtPct0(prob), "logistic model, " + trust]];
  if (hasCost) { const ex = sale - cost; items.push(["Exact profit (with your cost)", fmtMoney(ex), "margin " + fmtN(mg(ex), 1) + "%; prediction was off by " + fmtSMoney(pr.yhat - ex), true]); }
  $("dc-kpis").innerHTML = kpiHTML(items);
  const warns = [];
  if (inp.list < META.listMin || inp.list > META.listMax) warns.push("List price is outside the range of past sales (" + fmtMoney(META.listMin) + " to " + fmtMoney(META.listMax) + "), so the prediction is an extrapolation.");
  if (inp.discPct > META.discMax) warns.push("No past sale had a discount above " + fmtN(META.discMax, 1) + "%. Predictions beyond that are extrapolation.");
  if (!DATA.some(r => r.vehicle === inp.vehicle && r.type === inp.type)) warns.push("There is no past sale of a " + inp.type.toLowerCase() + " " + inp.vehicle + "; the list price shown is an estimate.");
  if (hasCost && cost >= inp.list) warns.push("Dealer cost is at or above the list price.");
  $("dc-warn").innerHTML = warns.length ? '<div class="callout warn">' + warns.map(esc).join("<br>") + "</div>" : "";
  drawDealCurve(inp, M, hasCost ? cost : null);
  renderComparables(inp, pr);
}
function drawDealCurve(inp, M, cost) {
  const c = canvas("dc-chart", 340), dMax = Math.max(8, Math.ceil(META.discMax) + 2), pts = [];
  for (let d = 0; d <= dMax + 1e-9; d += 0.1) { const q = regPredict(M, Object.assign({}, inp, {discPct:d})); pts.push(Object.assign({d:d, sale:inp.list * (1 - d / 100)}, q)); }
  const vals = [0]; pts.forEach(p => vals.push(p.lo95, p.hi95)); if (cost !== null) pts.forEach(p => vals.push(p.sale - cost));
  const m = {l:64, r:16, t:22, b:46}, xt = niceTicks(0, dMax, 8), yt = niceTicks(minOf(vals), maxOf(vals), 6);
  const x = lin(xt.lo, xt.hi, m.l, c.W - m.r), y = lin(yt.lo, yt.hi, c.H - m.b, m.t);
  S("rect", {x:x(META.discMax), y:m.t, width:x(xt.hi) - x(META.discMax), height:c.H - m.b - m.t, fill:"#f1f5f9"}, c.svg);
  T(c.svg, (x(META.discMax) + x(xt.hi)) / 2, m.t + 12, "beyond past discounts", {"text-anchor":"middle", "font-size":11, fill:TXT});
  yAxis(c, m, y, yt.ticks, fmtMoneyShort, "Gross profit");
  xt.ticks.forEach(t => T(c.svg, x(t), c.H - m.b + 16, fmtN(t, 0) + "%", {"text-anchor":"middle", "font-size":11, fill:TXT}));
  T(c.svg, (m.l + c.W - m.r) / 2, c.H - 8, "Discount (% of list price)", {"text-anchor":"middle", "font-size":11, fill:TXT});
  const area = (lo, hi, op) => S("path", {d:"M" + pts.map(p => x(p.d) + "," + y(hi(p))).join(" L") + " L" + pts.slice().reverse().map(p => x(p.d) + "," + y(lo(p))).join(" L") + " Z", fill:PALETTE[0], "fill-opacity":op}, c.svg);
  area(p => p.lo95, p => p.hi95, 0.10); area(p => p.lo80, p => p.hi80, 0.18);
  if (yt.lo < 0) S("line", {x1:m.l, x2:c.W - m.r, y1:y(0), y2:y(0), stroke:"#111827"}, c.svg);
  S("path", {d:"M" + pts.map(p => x(p.d) + "," + y(p.yhat)).join(" L"), fill:"none", stroke:PALETTE[0], "stroke-width":2.5}, c.svg);
  if (cost !== null) S("path", {d:"M" + pts.map(p => x(p.d) + "," + y(p.sale - cost)).join(" L"), fill:"none", stroke:PALETTE[2], "stroke-width":2, "stroke-dasharray":"6 4"}, c.svg);
  const cur = regPredict(M, inp), dot = S("circle", {cx:x(inp.discPct), cy:y(cur.yhat), r:6.5, fill:"#fff", stroke:PALETTE[0], "stroke-width":3}, c.svg);
  hover(dot, () => "<b>Your deal: " + fmtN(inp.discPct, 1) + "% discount</b><br>Predicted profit " + fmtMoney(cur.yhat) + "<br>95% range " + fmtMoney(cur.lo95) + " to " + fmtMoney(cur.hi95));
  for (let i = 0; i < pts.length; i += 5) { const p = pts[i], h = S("circle", {cx:x(p.d), cy:y(p.yhat), r:8, fill:"transparent"}, c.svg);
    hover(h, () => "<b>" + fmtN(p.d, 1) + "% discount</b><br>Sale price " + fmtMoney(p.sale) + "<br>Predicted profit " + fmtMoney(p.yhat) + " (margin " + fmtN(p.yhat / p.sale * 100, 1) + "%)" + (cost !== null ? "<br>Exact profit with your cost " + fmtMoney(p.sale - cost) : "")); }
  xAxisLine(c, m);
  const items = [{label:"Predicted profit", color:PALETTE[0], line:true}, {label:"80% / 95% range", color:PALETTE[0], op:0.25}];
  if (cost !== null) items.push({label:"Exact profit with your cost", color:PALETTE[2], line:true, dash:"6 3"});
  legend(c, items, m.l, 12);
  const line = lineData().line, be = pts.find(p => p.yhat <= 0), mt = pts.find(p => p.yhat / p.sale * 100 < line), slope = pts.length > 1 ? (pts[10].yhat - pts[0].yhat) : 0;
  let note = "Each extra 1% of discount " + (slope < 0 ? "lowers" : "raises") + " predicted profit by about " + fmtMoney(Math.abs(slope)) + " for this deal. ";
  if (Math.abs(slope) < 1) note = "This model has no discount term, so the curve is flat. Pick a model that includes discount. ";
  note += mt ? (mt.d === 0 ? "Predicted margin is below " + line + "% even with no discount. " : "Predicted margin stays at or above " + line + "% up to about " + fmtN(mt.d - 0.1, 1) + "% discount. ")
    : "Predicted margin stays above " + line + "% across the whole range. ";
  note += be ? "Predicted profit reaches zero at about " + fmtN(be.d, 1) + "% discount." : "";
  if (cost !== null) { const exBe = 100 * (1 - cost / inp.list); note += " With your cost, the exact break-even discount is " + fmtN(exBe, 1) + "%."; }
  $("dc-curve-note").textContent = note;
}
function renderComparables(inp, pr) {
  let pool = DATA.filter(r => r.make === inp.make && r.type === inp.type), what = inp.type.toLowerCase() + " " + inp.make + " sales";
  if (pool.length < 3) { pool = DATA.filter(r => r.type === inp.type); what = inp.type.toLowerCase() + " sales (too few " + inp.make + " sales of this type)"; }
  const comp = pool.slice().sort((a, b) => Math.abs(a.list - inp.list) - Math.abs(b.list - inp.list)).slice(0, 5);
  $("dc-comp-note").innerHTML = "The " + comp.length + " " + esc(what) + " with the closest list price. Their average profit is <b>" + fmtMoney(mean(comp.map(r => r.profit))) +
    "</b> (margin " + fmtN(mean(comp.map(r => r.margin)), 1) + "%), against the model's " + fmtMoney(pr.yhat) + ".";
  $("dc-comp").innerHTML = tbl(["Sale", "Date", "Vehicle", "List price", "Discount", "Profit", "Margin"], comp.map(r => [r.id, r.date, r.vehicle, fmtMoney(r.list), fmtN(r.discPct, 1) + "%", fmtMoney(r.profit), fmtN(r.margin, 1) + "%"]));
}
function setupDeal() {
  const veh = Object.keys(P.catalog).sort();
  fillSelect("dc-vehicle", veh.map(v => [v, v]), veh[0]);
  fillSelect("dc-type", [...new Set(DATA.map(r => r.type))].sort().map(v => [v, v]), "New");
  fillSelect("dc-pay", [...new Set(DATA.map(r => r.pay))].sort().map(v => [v, v]));
  fillSelect("dc-person", PEOPLE.map(v => [v, v]));
  fillSelect("dc-model", REG.models.filter(m => m.key !== "base").map(m => [m.key, m.name + (m.key === REG.best ? " (best)" : "")]), REG.best === "base" ? "m2" : REG.best);
  const most = DATA.reduce((acc, r) => (acc[r.vehicle] = (acc[r.vehicle] || 0) + 1, acc), {});
  $("dc-vehicle").value = Object.keys(most).sort((a, b) => most[b] - most[a])[0];
  dealDefaultPrice();
  $("dc-disc").max = Math.max(8, Math.ceil(META.discMax) + 2);
  $("dc-disc").value = Math.round(mean(DATA.map(r => r.discPct)) * 10) / 10;
  ["dc-vehicle", "dc-type"].forEach(id => $(id).addEventListener("input", () => { dealDefaultPrice(); safe("deal", renderDeal); }));
  fillSelect("dc-line", P.low.lines.map(l => [l, "Below " + l + "% margin"]), P.low.default);
  ["dc-pay", "dc-person", "dc-list", "dc-disc", "dc-cost", "dc-model"].forEach(id => $(id).addEventListener("input", () => safe("deal", renderDeal)));
  $("dc-line").addEventListener("input", () => { $("ev-line").value = val("dc-line"); safe("deal", renderDeal); safe("evaluation", renderLine); });
}

/* ------------------------------------------------------------------ 5. evaluation */
function renderEvaluation() {
  const base = REG.models[0];
  $("ev-reg").innerHTML = tbl(["Model", "Parameters", "R² (fit to known sales)", "Error on unseen sales (MAE)", "RMSE", "vs baseline", "95% range coverage", ""],
    REG.models.map(m => [m.name, m.k, m.key === "base" ? "-" : fmtN(m.r2, 3), fmtMoney(m.looMae), fmtMoney(m.looRmse),
      m.key === "base" ? "-" : fmtSigned((m.looMae / base.looMae - 1) * 100, 0) + "%", fmtPct0(m.coverage), m.key === REG.best ? badge("most accurate", "good") : ""]), new Set([REG.models.find(m => m.key === REG.best).name])) +
    '<p class="note">R² always rises as predictors are added, but the error on unseen sales is what matters for prediction. Coverage near 95% means the ranges in the deal calculator are honest.</p>';
  fillSelect("ev-model", REG.models.map(m => [m.key, m.name]), REG.best);
  $("ev-model").addEventListener("input", () => safe("evaluation", drawEval));
  drawEval();
  $("ev-lines").innerHTML = tbl(["Low-margin line", "Low-margin deals", "Guessing accuracy", "Logistic accuracy", "Logistic AUC", "Tree accuracy", "Tree AUC", "Verdict"],
    P.low.lines.map(l => { const d = P.low.byLine[l], b = d.results[0], lg = d.results[1], tr = d.results[2], a = Math.max(lg.auc, tr.auc);
      return ["Below " + l + "%", d.nLow + " of " + DATA.length + " (" + fmtPct0(d.share) + ")", fmtPct0(b.acc), fmtPct0(lg.acc), fmtN(lg.auc, 2), fmtPct0(tr.acc), fmtN(tr.auc, 2),
        a >= 0.7 ? badge("predictable", "good") : a >= 0.6 ? badge("weak", "ns") : badge("not predictable", "warn")]; }), new Set(["Below " + P.low.default + "%"])) +
    '<p class="note">All scores are leave-one-out. An AUC of 0.7 or more is treated as usable.</p>';
  fillSelect("ev-line", P.low.lines.map(l => [l, "Below " + l + "% margin"]), P.low.default);
  $("ev-line").addEventListener("input", () => { $("dc-line").value = val("ev-line"); safe("evaluation", renderLine); safe("deal", renderDeal); });
  renderLine();
  $("ev-pay-rules").innerHTML = rulesHTML(P.pay.rules);
  const pay = P.pay;
  $("ev-pay").innerHTML = tbl(["Model", "Accuracy"].concat(pay.classes.map(c => "Correct when " + c)), pay.results.map((r, i) => [r.name, fmtPct0(r.acc)].concat(pay.classes.map(c => fmtPct0(r.recall[c]))))) +
    '<p class="note">If the tree is no more accurate than always guessing the most common method, payment method simply cannot be predicted from these columns.</p>';
}
function renderLine() {
  const d = P.low.byLine[val("ev-line")];
  $("ev-hi").innerHTML = tbl(["Model", "Accuracy", "Sensitivity (low-margin caught)", "Specificity (others left alone)", "AUC", ""],
    d.results.map((r, i) => [r.name, fmtPct0(r.acc), fmtPct0(r.sens), fmtPct0(r.spec), fmtN(r.auc, 2),
      i === 0 ? badge("baseline", "ns") : r.auc >= 0.7 ? badge("usable", "good") : badge("not usable", "warn")]), new Set([d.best])) +
    '<p class="note">' + d.nLow + " of " + DATA.length + " past deals (" + fmtPct0(d.share) + ") had a margin below " + d.line + "%. Probability cut-off 0.5: lowering it would catch more low-margin deals (higher sensitivity) at the cost of more false alarms.</p>";
  const best = d.results.find(r => r.name === d.best), cm = best.cm;
  $("ev-cm-h").textContent = "Confusion matrix: " + best.name.toLowerCase() + ", line " + d.line + "%";
  $("ev-cm").innerHTML = tbl(["", "Predicted: " + d.classes[0], "Predicted: " + d.classes[1]], [["Actual: " + d.classes[0], cm[0][0], cm[0][1]], ["Actual: " + d.classes[1], cm[1][0], cm[1][1]]]);
  $("ev-odds").innerHTML = tbl(["Predictor", "Odds multiplier"], d.odds.map(o => [o.name, fmtN(o.or, 2)]));
  $("ev-hi-rules").innerHTML = rulesHTML(d.rules);
}
const rulesHTML = rs => rs.map(r => "<li>IF " + (r.path.length ? r.path.map(esc).join(" AND ") : "(any sale)") + " THEN <b>" + esc(r.pred) + "</b> (" + r.n + " sales, " + fmtPct0(r.share) + " of them)</li>").join("");
function drawEval() {
  const M = REG.models.find(m => m.key === val("ev-model")), act = DATA.map(r => r.profit), pr = M.looPred, c = canvas("ev-chart", 360);
  const all = act.concat(pr), lo = minOf(all), hi = maxOf(all), pad = (hi - lo) * 0.05, t = niceTicks(lo - pad, hi + pad, 6), m = {l:64, r:16, t:16, b:46};
  const x = lin(t.lo, t.hi, m.l, c.W - m.r), y = lin(t.lo, t.hi, c.H - m.b, m.t);
  yAxis(c, m, y, t.ticks, fmtMoneyShort, "Actual gross profit");
  t.ticks.forEach(v => { S("line", {x1:x(v), x2:x(v), y1:m.t, y2:c.H - m.b, stroke:GRID}, c.svg); T(c.svg, x(v), c.H - m.b + 16, fmtMoneyShort(v), {"text-anchor":"middle", "font-size":11, fill:TXT}); });
  T(c.svg, (m.l + c.W - m.r) / 2, c.H - 8, "Predicted profit (model built without that sale)", {"text-anchor":"middle", "font-size":11, fill:TXT});
  S("line", {x1:x(t.lo), y1:y(t.lo), x2:x(t.hi), y2:y(t.hi), stroke:"#111827", "stroke-dasharray":"6 4"}, c.svg);
  DATA.forEach((r, i) => { const d = S("circle", {cx:x(pr[i]), cy:y(act[i]), r:5, fill:PALETTE[0], "fill-opacity":0.75, stroke:"#fff"}, c.svg);
    hover(d, () => "<b>" + esc(r.id) + " - " + esc(r.vehicle) + "</b><br>Actual " + fmtMoney(act[i]) + "<br>Predicted " + fmtMoney(pr[i]) + "<br>Error " + fmtSMoney(act[i] - pr[i])); });
  xAxisLine(c, m);
  T(c.svg, m.l + 8, m.t + 14, "Error on unseen sales: " + fmtMoney(M.looMae) + " on average", {"font-size":12, fill:"#111827"});
  $("ev-coef").innerHTML = tbl(["Predictor", "Coefficient", "Std error", "p-value", "95% CI"], M.colNames.map((nm, i) => [nm, fmtN(M.beta[i], 0), fmtN(M.se[i], 0),
    M.p[i] < 0.001 ? "< 0.001" : fmtN(M.p[i], 3), fmtN(M.lo[i], 0) + " to " + fmtN(M.hi[i], 0)]));
}

/* ------------------------------------------------------------------ start */
function renderAll() { safe("findings", renderFindings); safe("forecast", renderForecast); safe("Monte Carlo", runMC); safe("projections", runSP); safe("deal", renderDeal); safe("evaluation", renderEvaluation); }
safe("setup", () => { setupForecast(); setupMC(); setupSP(); setupDeal(); });
renderAll();
let resizeTimer = null;
window.addEventListener("resize", () => { clearTimeout(resizeTimer); resizeTimer = setTimeout(() => { safe("forecast", drawForecast); safe("Monte Carlo", runMC); safe("projections", runSP); safe("deal", renderDeal); safe("evaluation", drawEval); }, 150); });
</script>
</body>
</html>
"""

# ----------------------------------------------------------------------------
# 10. SAVE THE PAGE, PRINT A SHORT SUMMARY, OPEN IT
# ----------------------------------------------------------------------------
page = PAGE.replace("__RECORDS_JSON__", records_json).replace("__PAYLOAD_JSON__", payload_json)
output = folder / "sales_predictive_report.html"
output.write_text(page, encoding="utf-8")

print(f"Report saved to {output}  ({n} sales, {len(labels)} full months)\n")
print("KEY FINDINGS")
for f in findings:
    print(" -", htmllib.unescape(re.sub(r"<[^>]+>", "", f)))
print()
webbrowser.open(output.as_uri())
