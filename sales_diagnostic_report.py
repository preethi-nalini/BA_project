"""
Car dealer sales: DIAGNOSTIC analysis report  ("why did it happen?").

What you get (one self-contained HTML file that opens in your browser):
  1. Key diagnostic findings, written automatically from the statistics.
  2. Interactive drill-down
       - Variance bridge: pick a month and see which makes / people / payment types explain
         the gap between that month and a normal month (volume vs price effect included).
       - Click-through drill-down: click a bar to dig from month -> make -> salesperson -> single sale.
  3. Discount vs margin explorer (scatter, trend lines, discount bands, "what if we cap discounts?").
  4. Statistical tests: normality, correlation, t-test, Mann-Whitney, ANOVA, Kruskal-Wallis,
     chi-square (with permutation p-values) and a Holm multiple-testing correction.
  5. Multiple regression for margin and gross profit, with residual / influence diagnostics.

How to run (Terminal, inside the folder that holds this file and car_dealer_sales.xlsx):
    pip install pandas openpyxl numpy scipy
    python3 sales_diagnostic_report.py

The statistics are calculated in Python (scipy); the interactive parts run in the browser.
The HTML needs no internet connection.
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

ALPHA = 0.05      # significance level used for the "significant / not significant" labels
N_PERM = 5000     # shuffles for the permutation chi-square test
SEED = 42

# ----------------------------------------------------------------------------
# 1. READ THE EXCEL FILE
# ----------------------------------------------------------------------------
folder = Path(__file__).parent
excel_file = folder / "car_dealer_sales.xlsx"
raw = pd.read_excel(excel_file, sheet_name="Sales")

# Keep only real sales rows (drops the TOTAL row and the note at the bottom)
raw = raw[raw["Sale ID"].astype(str).str.startswith("S")].reset_index(drop=True)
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
            [("pay", "person"), ("pay", "type"), ("make", "type"), ("person", "type"), ("person", "make")]]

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
else:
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
if chi_sig:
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
# 7. THE REPORT PAGE (HTML + CSS + JavaScript)
# ----------------------------------------------------------------------------
PAGE = r"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Car Dealer Sales - Diagnostic Analysis</title>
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
</style>
</head>
<body>
<header>
  <h1>Car Dealer Sales - Diagnostic Analysis</h1>
  <p id="sub"></p>
  <nav><a href="#findings">Findings</a><a href="#drill">Drill-down</a><a href="#discount">Discount explorer</a>
       <a href="#tests">Statistical tests</a><a href="#regression">Regression</a><a href="#notes">How to read this</a></nav>
</header>
<main>
  <section id="findings">
    <h2>Key diagnostic findings</h2>
    <ul class="findings" id="findings-list"></ul>
    <p class="note" style="margin-top:8px">Written automatically from the statistics below. They describe
      <b>associations in this spreadsheet</b>; none of them proves a cause.</p>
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
<div id="tip"></div>

<script>
"use strict";
const DATA = __RECORDS_JSON__;
const STATS = __STATS_JSON__;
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

/* ------------------------------------------------------------------ wiring */
function fillSelect(id, opts, def) { const s = $(id); s.innerHTML = opts.map(o => '<option value="' + o[0] + '">' + esc(o[1]) + "</option>").join(""); if (def !== undefined) s.value = def; }
const REDRAW = {bridge:drawBridge, gm:drawGM, rg:() => drawResid(), dd:renderDrill, dx:renderDx};
function safe(name, fn) { try { fn(); } catch (e) { console.error(name, e); const el = document.createElement("p"); el.className = "note"; el.textContent = "Could not draw " + name + ": " + e.message; document.body.appendChild(el); } }
function renderAll() { safe("findings", renderFindings); safe("bridge", drawBridge); safe("drill", renderDrill); safe("explorer", renderDx);
  safe("tests", renderTests); safe("group means", drawGM); safe("regression", renderRegression); }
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
  renderAll();
}
let resizeTimer = null;
window.addEventListener("resize", () => { clearTimeout(resizeTimer); resizeTimer = setTimeout(() => { safe("bridge", drawBridge); safe("drill", renderDrill); safe("explorer", renderDx); safe("group means", drawGM); safe("regression", drawResid); }, 150); });
setup();
</script>
</body>
</html>
"""

# ----------------------------------------------------------------------------
# 8. SAVE THE PAGE, PRINT A SHORT SUMMARY, OPEN IT
# ----------------------------------------------------------------------------
page = (PAGE.replace("__RECORDS_JSON__", records_json)
            .replace("__STATS_JSON__", stats_json))
output = folder / "sales_diagnostic_report.html"
output.write_text(page, encoding="utf-8")

print(f"Report saved to {output}  ({n} sales, {n_tests} tests, {len(models)} regression models)\n")
print("KEY FINDINGS")
for f in findings:
    text = htmllib.unescape(re.sub(r"<[^>]+>", "", f))
    print(" -", text)
print()
webbrowser.open(output.as_uri())
