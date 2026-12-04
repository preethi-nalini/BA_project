from pathlib import Path

import pandas as pd
import plotly.graph_objects as go
from plotly.subplots import make_subplots

# --- 1. Read the Excel file (must be in the same folder as this script) ---
folder = Path(__file__).parent
df = pd.read_excel(folder / "car_dealer_sales.xlsx", sheet_name="Sales")

# The sheet has a TOTAL row and a note at the bottom; keep only real sales
df = df[df["Sale ID"].astype(str).str.startswith("S")].copy()

df["Date"] = pd.to_datetime(df["Date"])
df["Month"] = df["Date"].dt.strftime("%Y-%m")
df = df.rename(columns={"Sale Price ($)": "Revenue", "Gross Profit ($)": "Profit"})

# --- 2. Summarise the data ---
monthly = df.groupby("Month")[["Revenue", "Profit"]].sum().reset_index()
by_person = df.groupby("Salesperson")["Revenue"].sum().sort_values(ascending=False)
by_make = df.groupby("Make")["Sale ID"].count()
by_type = df.groupby("Type")["Revenue"].sum()


def sales_table(column):
    """Units, revenue, profit and margin for each value in `column`, plus a total row."""
    t = df.groupby(column).agg(
        Units=("Sale ID", "count"),
        Revenue=("Revenue", "sum"),
        Profit=("Profit", "sum"),
    )
    t["Margin %"] = t["Profit"] / t["Revenue"] * 100
    t = t.sort_values("Revenue", ascending=False)
    t.loc["TOTAL"] = [
        t["Units"].sum(),
        t["Revenue"].sum(),
        t["Profit"].sum(),
        t["Profit"].sum() / t["Revenue"].sum() * 100,
    ]
    return t


formats = {
    "Units": "{:,.0f}".format,
    "Revenue": "${:,.0f}".format,
    "Profit": "${:,.0f}".format,
    "Margin %": "{:.1f}%".format,
}

# --- Print make-wise and type-wise sales on the console ---
print("\n=== MAKE-WISE SALES ===")
print(sales_table("Make").to_string(formatters=formats))

print("\n=== TYPE-WISE SALES (New vs Used) ===")
print(sales_table("Type").to_string(formatters=formats))
print()

# --- 3. Build a 2x2 dashboard ---
fig = make_subplots(
    rows=2, cols=2,
    specs=[[{}, {}], [{}, {"type": "domain"}]],
    subplot_titles=(
        "Monthly Revenue & Profit",
        "Revenue by Salesperson",
        "Revenue: New vs Used",
        "Units Sold by Make",
    ),
)

fig.add_trace(go.Bar(x=monthly["Month"], y=monthly["Revenue"], name="Revenue"), row=1, col=1)
fig.add_trace(go.Bar(x=monthly["Month"], y=monthly["Profit"], name="Profit"), row=1, col=1)
fig.add_trace(go.Bar(x=by_person.index, y=by_person.values, name="Revenue",
                     showlegend=False), row=1, col=2)
fig.add_trace(go.Bar(x=by_type.index, y=by_type.values, name="Revenue",
                     showlegend=False), row=2, col=1)
fig.add_trace(go.Pie(labels=by_make.index, values=by_make.values, name="Units"), row=2, col=2)

fig.update_yaxes(tickprefix="$", tickformat=",")
fig.update_layout(
    title_text="Car Dealer Sales Dashboard (2026)",
    height=800,
    barmode="group",
    template="plotly_white",
)

# --- 4. Save as HTML and open it in your browser ---
output = folder / "sales_chart.html"
fig.write_html(output, auto_open=True)
print(f"Chart saved to {output}")
