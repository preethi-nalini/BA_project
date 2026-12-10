"""
Car dealer sales: descriptive statistics + all common chart types in one HTML report.

How to run (Terminal, inside the folder that holds this file and car_dealer_sales.xlsx):
    pip install pandas openpyxl matplotlib numpy
    python3 sales_analysis_report.py

The report is saved as sales_analysis_report.html and opens in your browser automatically.
"""
import base64
import io
import webbrowser
from html import escape
from pathlib import Path
from string import Template

import matplotlib

matplotlib.use("Agg")  # draw charts into memory (no pop-up windows)
import matplotlib.dates as mdates
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from matplotlib.ticker import FuncFormatter

# ----------------------------------------------------------------------------
# 1. LOAD AND CLEAN THE DATA
# ----------------------------------------------------------------------------
folder = Path(__file__).parent
excel_file = folder / "car_dealer_sales.xlsx"
df = pd.read_excel(excel_file, sheet_name="Sales")

# Keep only real sales rows (drops the TOTAL row and the note at the bottom)
df = df[df["Sale ID"].astype(str).str.startswith("S")].reset_index(drop=True)

df = df.rename(columns={
    "Dealer Cost ($)": "Dealer Cost",
    "List Price ($)": "List Price",
    "Discount ($)": "Discount",
    "Sale Price ($)": "Sale Price",
    "Gross Profit ($)": "Gross Profit",
})
df["Date"] = pd.to_datetime(df["Date"])
df["Margin %"] = pd.to_numeric(df["Margin %"]) * 100  # stored as a fraction in Excel
for col in ["Dealer Cost", "List Price", "Discount", "Sale Price", "Gross Profit"]:
    df[col] = pd.to_numeric(df[col])

# Extra columns we will need
df["Discount %"] = df["Discount"] / df["List Price"] * 100
df["Month"] = df["Date"].dt.to_period("M")
df["Vehicle"] = df["Make"] + " " + df["Model"]

full_months = pd.period_range(df["Month"].min(), df["Month"].max(), freq="M")
month_labels = [p.strftime("%b") for p in full_months]

NUM_COLS = ["Dealer Cost", "List Price", "Discount", "Sale Price",
            "Gross Profit", "Margin %", "Discount %"]
DISPLAY = {"Dealer Cost": "Dealer Cost ($)", "List Price": "List Price ($)",
           "Discount": "Discount ($)", "Sale Price": "Sale Price ($)",
           "Gross Profit": "Gross Profit ($)", "Margin %": "Margin (%)",
           "Discount %": "Discount (%)"}


# ----------------------------------------------------------------------------
# 2. DESCRIPTIVE STATISTICS
# ----------------------------------------------------------------------------
def describe_numeric(s):
    """Return a dictionary of descriptive statistics for one numeric column."""
    s = s.dropna()
    q1, q3 = s.quantile(0.25), s.quantile(0.75)
    iqr = q3 - q1

    counts = s.round(2).value_counts()
    if counts.max() == 1:
        mode = "No mode"
    else:
        modes = sorted(counts[counts == counts.max()].index)
        mode = ", ".join(f"{m:,.2f}" for m in modes[:3]) + (" ..." if len(modes) > 3 else "")

    outliers = int(((s < q1 - 1.5 * iqr) | (s > q3 + 1.5 * iqr)).sum())
    return {
        "Count": len(s),
        "Mean": s.mean(),
        "Median": s.median(),
        "Mode": mode,
        "Minimum": s.min(),
        "Q1 (25th percentile)": q1,
        "Q3 (75th percentile)": q3,
        "Maximum": s.max(),
        "Range (Max - Min)": s.max() - s.min(),
        "Interquartile range (IQR)": iqr,
        "Standard deviation": s.std(),
        "Variance": s.var(),
        "Coefficient of variation (%)": s.std() / s.mean() * 100 if s.mean() else np.nan,
        "Standard error of mean": s.sem(),
        "Skewness": s.skew(),
        "Kurtosis (excess)": s.kurt(),
        "Outliers (1.5 x IQR rule)": outliers,
    }


def fmt(v):
    """Format a number (or text) for display in an HTML table."""
    if isinstance(v, str):
        return v
    if isinstance(v, (int, np.integer)):
        return f"{v:,}"
    if pd.isna(v):
        return "-"
    return f"{v:,.2f}"


def html_table(headers, rows, highlight=()):
    head = "".join(f"<th>{escape(str(h))}</th>" for h in headers)
    body = ""
    for r in rows:
        cls = ' class="key"' if r[0] in highlight else ""
        body += f"<tr{cls}>" + "".join(f"<td>{escape(str(c))}</td>" for c in r) + "</tr>"
    return (f'<div class="table-wrap"><table><thead><tr>{head}</tr></thead>'
            f"<tbody>{body}</tbody></table></div>")


stats = {c: describe_numeric(df[c]) for c in NUM_COLS}
stat_names = list(next(iter(stats.values())).keys())
stats_rows = [[name] + [fmt(stats[c][name]) for c in NUM_COLS] for name in stat_names]
stats_table = html_table(["Statistic"] + [DISPLAY[c] for c in NUM_COLS], stats_rows,
                         highlight={"Mean", "Median", "Mode", "Range (Max - Min)",
                                    "Interquartile range (IQR)", "Standard deviation"})


def group_stats_table(value, by):
    headers = [by, "Count", "Mean", "Median", "Std dev", "Min", "Q1", "Q3", "Max", "Range", "IQR"]
    rows = []
    for name, s in df.groupby(by)[value]:
        q1, q3 = s.quantile(0.25), s.quantile(0.75)
        vals = [len(s), s.mean(), s.median(), s.std(), s.min(), q1, q3, s.max(),
                s.max() - s.min(), q3 - q1]
        rows.append([name] + [fmt(v) for v in vals])
    return f"<h4>{escape(value)} by {escape(by.lower())}</h4>" + html_table(headers, rows)


group_tables = (group_stats_table("Sale Price", "Make")
                + group_stats_table("Sale Price", "Type")
                + group_stats_table("Gross Profit", "Salesperson")
                + group_stats_table("Gross Profit", "Payment"))


def freq_table(col):
    g = df.groupby(col).agg(Count=("Sale ID", "count"), Revenue=("Sale Price", "sum"),
                            AvgPrice=("Sale Price", "mean"),
                            AvgProfit=("Gross Profit", "mean")).sort_values("Count", ascending=False)
    total = g["Count"].sum()
    rows = [[r.Index, f"{r.Count:,}", f"{r.Count / total * 100:.1f}%", f"${r.Revenue:,.0f}",
             f"${r.AvgPrice:,.0f}", f"${r.AvgProfit:,.0f}"] for r in g.itertuples()]
    modes = ", ".join(map(str, g.index[g["Count"] == g["Count"].max()]))
    headers = [col, "Count", "Share", "Revenue", "Avg sale price", "Avg profit"]
    return (f'<div class="card"><h4>{escape(col)}</h4>'
            f'<p class="note">Mode (most frequent): <b>{escape(modes)}</b></p>'
            f"{html_table(headers, rows)}</div>")


freq_tables = "".join(freq_table(c) for c in ["Make", "Type", "Salesperson", "Payment"])

# ----------------------------------------------------------------------------
# 3. KEY FIGURES AND QUICK INSIGHTS
# ----------------------------------------------------------------------------
total_rev = df["Sale Price"].sum()
total_profit = df["Gross Profit"].sum()
kpi_items = [
    ("Cars sold", f"{len(df):,}"),
    ("Total revenue", f"${total_rev:,.0f}"),
    ("Total gross profit", f"${total_profit:,.0f}"),
    ("Overall margin", f"{total_profit / total_rev * 100:.1f}%"),
    ("Average sale price", f"${df['Sale Price'].mean():,.0f}"),
    ("Median sale price", f"${df['Sale Price'].median():,.0f}"),
]
kpis = "".join(f'<div class="kpi"><span>{escape(a)}</span><b>{escape(b)}</b></div>'
               for a, b in kpi_items)


def skew_text(sk):
    if sk > 0.5:
        return "right-skewed (a few expensive sales pull the mean above the median)"
    if sk < -0.5:
        return "left-skewed (a few cheap sales pull the mean below the median)"
    return "roughly symmetric"


rev_by_make = df.groupby("Make")["Sale Price"].sum()
rev_by_sp = df.groupby("Salesperson")["Sale Price"].sum()
margin_by_make = df.groupby("Make")["Gross Profit"].sum() / rev_by_make * 100
r_price_profit = df["List Price"].corr(df["Gross Profit"])
sp = stats["Sale Price"]

insights = [
    f"<b>{rev_by_make.idxmax()}</b> earns the most revenue (${rev_by_make.max():,.0f}); "
    f"<b>{margin_by_make.idxmax()}</b> has the best margin ({margin_by_make.max():.1f}%).",
    f"<b>{rev_by_sp.idxmax()}</b> is the top salesperson by revenue (${rev_by_sp.max():,.0f}).",
    f"Sale price: mean ${sp['Mean']:,.0f} vs median ${sp['Median']:,.0f}; the distribution is "
    f"{skew_text(sp['Skewness'])}.",
    f"Sale prices range from ${sp['Minimum']:,.0f} to ${sp['Maximum']:,.0f} "
    f"(range ${sp['Range (Max - Min)']:,.0f}); the middle 50% of sales span an IQR of "
    f"${sp['Interquartile range (IQR)']:,.0f}.",
    f"List price and gross profit have a correlation of r = {r_price_profit:.2f}.",
    f"{sp['Outliers (1.5 x IQR rule)']} sale(s) are outliers on sale price under the 1.5 x IQR rule.",
]
insights_html = "".join(f"<li>{i}</li>" for i in insights)

# ----------------------------------------------------------------------------
# 4. CHARTS
# ----------------------------------------------------------------------------
PALETTE = ["#2563eb", "#f97316", "#10b981", "#a855f7", "#ef4444", "#06b6d4", "#eab308"]
FIG = (6.4, 4.0)
plt.rcParams.update({
    "font.size": 10, "axes.spines.top": False, "axes.spines.right": False,
    "axes.grid": True, "grid.alpha": 0.3, "axes.axisbelow": True,
})
money = FuncFormatter(lambda v, _: f"${v / 1000:,.0f}K")


def k(v):
    return f"${v / 1000:,.0f}K"


def colors(n):
    return [PALETTE[i % len(PALETTE)] for i in range(n)]


charts = []


def add(title, note, fig):
    """Turn a matplotlib figure into an <img> card inside the HTML report."""
    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=110, bbox_inches="tight")
    plt.close(fig)
    b64 = base64.b64encode(buf.getvalue()).decode()
    charts.append(
        f'<div class="card"><h4>{escape(title)}</h4><p class="note">{escape(note)}</p>'
        f'<img src="data:image/png;base64,{b64}" alt="{escape(title)}"></div>')


# --- Bar chart ---
by_make = df.groupby("Make")["Sale Price"].sum().sort_values(ascending=False)
fig, ax = plt.subplots(figsize=FIG)
bars = ax.bar(by_make.index, by_make.values, color=PALETTE[0])
ax.bar_label(bars, labels=[k(v) for v in by_make.values], padding=3, fontsize=9)
ax.yaxis.set_major_formatter(money)
ax.set_ylabel("Revenue")
ax.margins(y=0.12)
add("Bar chart: revenue by make", "Compares a total across categories.", fig)

# --- Horizontal bar chart ---
by_sp = df.groupby("Salesperson")["Gross Profit"].sum().sort_values()
fig, ax = plt.subplots(figsize=FIG)
bars = ax.barh(by_sp.index, by_sp.values, color=PALETTE[2])
ax.bar_label(bars, labels=[k(v) for v in by_sp.values], padding=3, fontsize=9)
ax.xaxis.set_major_formatter(money)
ax.set_xlabel("Gross profit")
ax.margins(x=0.12)
add("Horizontal bar chart: gross profit by salesperson",
    "Good for long category names and rankings.", fig)

# --- Line chart (two axes) ---
monthly = df.groupby("Month")[["Sale Price", "Gross Profit"]].sum().reindex(full_months, fill_value=0)
x = np.arange(len(monthly))
fig, ax = plt.subplots(figsize=FIG)
l1, = ax.plot(x, monthly["Sale Price"], marker="o", color=PALETTE[0], label="Revenue (left axis)")
ax.set_ylabel("Revenue", color=PALETTE[0])
ax.yaxis.set_major_formatter(money)
ax2 = ax.twinx()
l2, = ax2.plot(x, monthly["Gross Profit"], marker="s", ls="--", color=PALETTE[1],
               label="Gross profit (right axis)")
ax2.set_ylabel("Gross profit", color=PALETTE[1])
ax2.yaxis.set_major_formatter(money)
ax2.grid(False)
ax2.spines["right"].set_visible(True)
ax.set_xticks(x)
ax.set_xticklabels(month_labels)
ax.legend(handles=[l1, l2], loc="upper right", fontsize=8)
add("Line chart: monthly revenue and profit", "Shows how values change over time.", fig)

# --- Area chart (cumulative) ---
daily = df.sort_values("Date")
cum = daily["Sale Price"].cumsum().to_numpy()
dates = daily["Date"].to_numpy()
fig, ax = plt.subplots(figsize=FIG)
ax.fill_between(dates, cum, alpha=0.25, color=PALETTE[3])
ax.plot(dates, cum, color=PALETTE[3])
ax.xaxis.set_major_locator(mdates.MonthLocator())
ax.xaxis.set_major_formatter(mdates.DateFormatter("%b"))
ax.yaxis.set_major_formatter(FuncFormatter(lambda v, _: f"${v / 1e6:,.1f}M"))
ax.set_ylabel("Cumulative revenue")
add("Area chart: cumulative revenue", "Shows how the total builds up over the year.", fig)


# --- Histograms ---
def histogram(col, color, title):
    s = df[col]
    fig, ax = plt.subplots(figsize=FIG)
    ax.hist(s, bins=12, color=color, edgecolor="white")
    ax.axvline(s.mean(), color="red", ls="--", label=f"Mean ${s.mean():,.0f}")
    ax.axvline(s.median(), color="black", ls=":", lw=2, label=f"Median ${s.median():,.0f}")
    ax.xaxis.set_major_formatter(money)
    ax.set_xlabel(col)
    ax.set_ylabel("Number of sales")
    ax.legend()
    add(title, "Shows the shape of a distribution; compare the mean and median lines.", fig)


histogram("Sale Price", PALETTE[0], "Histogram: sale price")
histogram("Gross Profit", PALETTE[2], "Histogram: gross profit per sale")

# --- Pie chart ---
units = df["Make"].value_counts()
fig, ax = plt.subplots(figsize=(5.2, 4.0))
ax.pie(units.values, labels=units.index, autopct="%1.1f%%", startangle=90,
       colors=colors(len(units)), wedgeprops=dict(edgecolor="white"))
add("Pie chart: share of units sold by make", "Shows each part as a share of the whole.", fig)

# --- Donut chart ---
pay = df.groupby("Payment")["Sale Price"].sum()
fig, ax = plt.subplots(figsize=(5.2, 4.0))
ax.pie(pay.values, labels=pay.index, autopct="%1.1f%%", startangle=90, pctdistance=0.78,
       colors=colors(len(pay)), wedgeprops=dict(width=0.45, edgecolor="white"))
ax.text(0, 0, f"${pay.sum() / 1e6:,.2f}M\ntotal", ha="center", va="center",
        fontsize=12, fontweight="bold")
add("Donut chart: revenue by payment method", "A pie chart with a hole; the centre can show the total.", fig)

# --- Grouped (clustered) column chart ---
pv = df.pivot_table(index="Salesperson", columns="Type", values="Sale Price",
                    aggfunc="sum", fill_value=0)
fig, ax = plt.subplots(figsize=FIG)
pv.plot(kind="bar", ax=ax, color=colors(pv.shape[1]), width=0.8, rot=20)
plt.setp(ax.get_xticklabels(), ha="right")
ax.yaxis.set_major_formatter(money)
ax.set_ylabel("Revenue")
ax.set_xlabel("")
ax.legend(title="Type")
add("Grouped column chart: revenue by salesperson, new vs used",
    "Places categories side by side so they can be compared directly.", fig)

# --- Stacked column chart ---
pv = df.pivot_table(index="Month", columns="Type", values="Sale Price",
                    aggfunc="sum", fill_value=0).reindex(full_months, fill_value=0)
fig, ax = plt.subplots(figsize=FIG)
pv.plot(kind="bar", stacked=True, ax=ax, color=colors(pv.shape[1]), width=0.75)
ax.set_xticklabels(month_labels, rotation=0)
ax.yaxis.set_major_formatter(money)
ax.set_ylabel("Revenue")
ax.set_xlabel("")
ax.legend(title="Type")
add("Stacked column chart: monthly revenue, new vs used",
    "Shows the total and how each part contributes to it.", fig)

# --- 100% stacked column chart ---
mix = pd.crosstab(df["Salesperson"], df["Payment"], normalize="index") * 100
fig, ax = plt.subplots(figsize=FIG)
mix.plot(kind="bar", stacked=True, ax=ax, color=colors(mix.shape[1]), width=0.75, rot=20)
for c in ax.containers:
    ax.bar_label(c, labels=[f"{v:.0f}%" if v >= 5 else "" for v in c.datavalues],
                 label_type="center", fontsize=8, color="white")
plt.setp(ax.get_xticklabels(), ha="right")
ax.set_ylim(0, 100)
ax.set_ylabel("% of the salesperson's sales")
ax.set_xlabel("")
ax.legend(title="Payment", bbox_to_anchor=(1.02, 1), loc="upper left")
add("100% stacked column chart: payment mix by salesperson",
    "Compares proportions rather than totals.", fig)

# --- Scatter plot with trend line ---
fig, ax = plt.subplots(figsize=FIG)
for t, c in zip(sorted(df["Type"].unique()), colors(df["Type"].nunique())):
    sub = df[df["Type"] == t]
    ax.scatter(sub["List Price"], sub["Gross Profit"], s=45, alpha=0.85, color=c,
               edgecolor="white", label=t)
slope, intercept = np.polyfit(df["List Price"], df["Gross Profit"], 1)
xs = np.linspace(df["List Price"].min(), df["List Price"].max(), 50)
ax.plot(xs, slope * xs + intercept, color="black", ls="--", lw=1.2, label="Trend line")
ax.xaxis.set_major_formatter(money)
ax.yaxis.set_major_formatter(money)
ax.set_xlabel("List price")
ax.set_ylabel("Gross profit")
ax.legend()
add("Scatter plot: list price vs gross profit",
    f"Shows the relationship between two numbers (correlation r = {r_price_profit:.2f}).", fig)

# --- Bubble chart ---
max_disc = df["Discount"].max() or 1
sizes = 30 + 600 * df["Discount"] / max_disc
fig, ax = plt.subplots(figsize=FIG)
for t, c in zip(sorted(df["Type"].unique()), colors(df["Type"].nunique())):
    sub = df[df["Type"] == t]
    ax.scatter(sub["List Price"], sub["Margin %"], s=sizes.loc[sub.index], alpha=0.55,
               color=c, edgecolor="white", label=t)
ax.xaxis.set_major_formatter(money)
ax.set_xlabel("List price")
ax.set_ylabel("Margin (%)")
legend_handles = [plt.Line2D([], [], marker="o", ls="", color=c, alpha=0.7, label=t)
                  for t, c in zip(sorted(df["Type"].unique()), colors(df["Type"].nunique()))]
ax.legend(handles=legend_handles, title="Type")
add("Bubble chart: list price vs margin, bubble size = discount",
    "A scatter plot where a third variable is shown by the size of each point.", fig)


# --- Box plots ---
def boxplot(value, by, title):
    order = df.groupby(by)[value].median().sort_values(ascending=False).index
    data = [df.loc[df[by] == g, value].to_numpy() for g in order]
    fig, ax = plt.subplots(figsize=FIG)
    bp = ax.boxplot(data, patch_artist=True, showmeans=True,
                    medianprops=dict(color="black", lw=1.5),
                    meanprops=dict(marker="D", markerfacecolor="white",
                                   markeredgecolor="black", markersize=5),
                    flierprops=dict(marker="o", markersize=4, alpha=0.6))
    for patch, c in zip(bp["boxes"], colors(len(data))):
        patch.set_facecolor(c)
        patch.set_alpha(0.75)
    ax.set_xticks(range(1, len(order) + 1))
    ax.set_xticklabels(order, rotation=15)
    ax.yaxis.set_major_formatter(money)
    ax.set_ylabel(value)
    add(title, "Box = Q1 to Q3 (the IQR), line = median, diamond = mean, "
               "whiskers = 1.5 x IQR, dots = outliers.", fig)


boxplot("Sale Price", "Make", "Box plot: sale price by make")
boxplot("Gross Profit", "Salesperson", "Box plot: gross profit by salesperson")

# --- Violin plot ---
types = sorted(df["Type"].unique())
data = [df.loc[df["Type"] == t, "Sale Price"].to_numpy() for t in types]
fig, ax = plt.subplots(figsize=FIG)
parts = ax.violinplot(data, showmeans=True, showmedians=True)
for body, c in zip(parts["bodies"], colors(len(types))):
    body.set_facecolor(c)
    body.set_alpha(0.6)
ax.set_xticks(range(1, len(types) + 1))
ax.set_xticklabels(types)
ax.yaxis.set_major_formatter(money)
ax.set_ylabel("Sale price")
add("Violin plot: sale price, new vs used",
    "Like a box plot, but the width shows where the values are concentrated.", fig)

# --- Pareto chart ---
rev_v = df.groupby("Vehicle")["Sale Price"].sum().sort_values(ascending=False)
cum_pct = rev_v.cumsum() / rev_v.sum() * 100
top, top_cum = rev_v.head(10), cum_pct.head(10)
x = np.arange(len(top))
fig, ax = plt.subplots(figsize=FIG)
ax.bar(x, top.values, color=PALETTE[0])
ax.set_xticks(x)
ax.set_xticklabels(top.index, rotation=45, ha="right")
ax.yaxis.set_major_formatter(money)
ax.set_ylabel("Revenue")
ax2 = ax.twinx()
ax2.plot(x, top_cum.values, color=PALETTE[4], marker="o")
ax2.axhline(80, color="grey", ls=":")
ax2.set_ylim(0, 105)
ax2.yaxis.set_major_formatter(FuncFormatter(lambda v, _: f"{v:.0f}%"))
ax2.set_ylabel("Cumulative share of revenue")
ax2.grid(False)
ax2.spines["right"].set_visible(True)
add("Pareto chart: top 10 vehicles by revenue",
    "Bars show revenue; the line shows the cumulative share (dotted line = 80%).", fig)

# --- Correlation heatmap ---
corr_cols = ["Dealer Cost", "List Price", "Discount", "Sale Price", "Gross Profit", "Margin %"]
corr = df[corr_cols].corr()
fig, ax = plt.subplots(figsize=(6.4, 5.2))
im = ax.imshow(corr, cmap="coolwarm", vmin=-1, vmax=1)
ax.grid(False)
ax.set_xticks(range(len(corr_cols)))
ax.set_yticks(range(len(corr_cols)))
ax.set_xticklabels(corr_cols, rotation=45, ha="right")
ax.set_yticklabels(corr_cols)
for i in range(len(corr_cols)):
    for j in range(len(corr_cols)):
        v = corr.iloc[i, j]
        ax.text(j, i, f"{v:.2f}", ha="center", va="center",
                color="white" if abs(v) > 0.6 else "black", fontsize=9)
fig.colorbar(im, ax=ax, fraction=0.046, pad=0.04)
add("Heatmap: correlation between numeric variables",
    "+1 = move together, -1 = move opposite, 0 = no linear relationship.", fig)

# ----------------------------------------------------------------------------
# 5. BUILD THE HTML PAGE
# ----------------------------------------------------------------------------
TEMPLATE = Template("""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Car Dealer Sales - Descriptive Analysis</title>
<style>
  body { font-family: -apple-system, "Segoe UI", Roboto, Arial, sans-serif; margin: 0;
         background: #f3f5f9; color: #1f2937; line-height: 1.5; }
  header { background: #1f3864; color: #fff; padding: 28px 40px 18px; }
  header h1 { margin: 0 0 4px; font-size: 26px; }
  header p { margin: 0 0 12px; opacity: .85; font-size: 14px; }
  nav a { color: #fff; margin-right: 18px; font-size: 14px; text-decoration: none;
          border-bottom: 1px solid rgba(255,255,255,.5); }
  main { max-width: 1280px; margin: 0 auto; padding: 24px 24px 60px; }
  section { margin-bottom: 36px; }
  h2 { border-left: 5px solid #2563eb; padding-left: 10px; margin: 0 0 14px; }
  h3 { margin: 22px 0 8px; }
  h4 { margin: 0 0 4px; font-size: 16px; }
  .kpis { display: grid; grid-template-columns: repeat(auto-fit, minmax(170px, 1fr)); gap: 12px; }
  .kpi { background: #fff; border-radius: 10px; padding: 14px 16px;
         box-shadow: 0 1px 3px rgba(0,0,0,.08); }
  .kpi span { display: block; font-size: 12px; color: #6b7280; text-transform: uppercase;
              letter-spacing: .04em; }
  .kpi b { font-size: 22px; }
  .grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(480px, 1fr)); gap: 18px; }
  .card { background: #fff; border-radius: 10px; padding: 16px;
          box-shadow: 0 1px 3px rgba(0,0,0,.08); }
  .card img { max-width: 100%; height: auto; display: block; margin: 0 auto; }
  .note { margin: 0 0 10px; font-size: 13px; color: #6b7280; }
  .table-wrap { overflow-x: auto; background: #fff; border-radius: 10px;
                box-shadow: 0 1px 3px rgba(0,0,0,.08); margin-bottom: 14px; }
  .card .table-wrap { box-shadow: none; margin-bottom: 0; }
  table { border-collapse: collapse; width: 100%; font-size: 13px; }
  th { background: #1f3864; color: #fff; padding: 8px 10px; text-align: right;
       white-space: nowrap; }
  td { padding: 7px 10px; text-align: right; border-bottom: 1px solid #e5e7eb;
       white-space: nowrap; }
  th:first-child, td:first-child { text-align: left; }
  tr.key td { background: #eef4ff; font-weight: 600; }
  tbody tr:hover td { background: #f9fafb; }
  tr.key:hover td { background: #e3edff; }
  ul { background: #fff; border-radius: 10px; padding: 14px 14px 14px 34px;
       box-shadow: 0 1px 3px rgba(0,0,0,.08); }
  dl { background: #fff; border-radius: 10px; padding: 14px 18px;
       box-shadow: 0 1px 3px rgba(0,0,0,.08); }
  dt { font-weight: 600; margin-top: 8px; }
  dd { margin: 0; color: #4b5563; font-size: 14px; }
</style>
</head>
<body>
<header>
  <h1>Car Dealer Sales - Descriptive Analysis</h1>
  <p>Source: $source &bull; $n sales &bull; $period</p>
  <nav><a href="#summary">Key figures</a><a href="#stats">Statistics</a>
       <a href="#freq">Categories</a><a href="#charts">Charts</a>
       <a href="#glossary">Glossary</a></nav>
</header>
<main>
  <section id="summary">
    <h2>Key figures</h2>
    <div class="kpis">$kpis</div>
    <h3>Quick insights</h3>
    <ul>$insights</ul>
  </section>

  <section id="stats">
    <h2>Descriptive statistics (numeric variables)</h2>
    $stats_table
    <h3>Statistics by group</h3>
    $group_tables
  </section>

  <section id="freq">
    <h2>Categorical variables (frequency and mode)</h2>
    <div class="grid">$freq_tables</div>
  </section>

  <section id="charts">
    <h2>Charts</h2>
    <div class="grid">$charts</div>
  </section>

  <section id="glossary">
    <h2>Glossary</h2>
    <dl>
      <dt>Mean</dt><dd>The average: the sum of all values divided by the count.</dd>
      <dt>Median</dt><dd>The middle value when the data is sorted; not affected by extreme values.</dd>
      <dt>Mode</dt><dd>The most frequent value. "No mode" means every value appears only once.</dd>
      <dt>Range</dt><dd>Maximum minus minimum.</dd>
      <dt>Quartiles and IQR</dt><dd>Q1 and Q3 are the 25th and 75th percentiles. IQR = Q3 - Q1, the spread of the middle 50% of the data.</dd>
      <dt>Standard deviation and variance</dt><dd>How far values typically sit from the mean (variance is the square of the standard deviation).</dd>
      <dt>Coefficient of variation</dt><dd>Standard deviation as a percentage of the mean, useful for comparing spread across variables with different units.</dd>
      <dt>Skewness</dt><dd>Positive means a long tail on the high side, negative a long tail on the low side, near 0 means symmetric.</dd>
      <dt>Kurtosis (excess)</dt><dd>Positive means heavier tails than a normal distribution, negative means lighter tails.</dd>
      <dt>Outlier (1.5 x IQR rule)</dt><dd>A value below Q1 - 1.5 x IQR or above Q3 + 1.5 x IQR.</dd>
    </dl>
  </section>
</main>
</body>
</html>
""")

html = TEMPLATE.substitute(
    source=escape(excel_file.name),
    n=f"{len(df):,}",
    period=f"{df['Date'].min():%d %b %Y} to {df['Date'].max():%d %b %Y}",
    kpis=kpis,
    insights=insights_html,
    stats_table=stats_table,
    group_tables=group_tables,
    freq_tables=freq_tables,
    charts="".join(charts),
)

output = folder / "sales_analysis_report.html"
output.write_text(html, encoding="utf-8")
print(f"Report saved to {output}")
webbrowser.open(output.as_uri())
