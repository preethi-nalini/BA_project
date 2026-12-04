"""
Car dealer sales: INTERACTIVE dashboard (descriptive statistics + dynamic charts).

What is dynamic?
  * Filters (make, type, salesperson, payment, date range, price range) re-calculate
    every statistic, table and chart instantly.
  * Click a bar, column or pie slice to filter by it; click it again to clear.
  * Every chart has its own dropdowns (group by, metric, variable, bins, chart style ...).
  * Hover over any bar, point, slice or box to see exact values.

How to run (Terminal, inside the folder that holds this file and car_dealer_sales.xlsx):
    pip install pandas openpyxl
    python3 sales_interactive_dashboard.py

The dashboard is saved as sales_interactive_dashboard.html and opens in your browser.
It is fully self-contained (no internet connection or chart library needed).
"""
import json
import webbrowser
from pathlib import Path

import pandas as pd

# ----------------------------------------------------------------------------
# 1. READ THE EXCEL FILE
# ----------------------------------------------------------------------------
folder = Path(__file__).parent
excel_file = folder / "car_dealer_sales.xlsx"
df = pd.read_excel(excel_file, sheet_name="Sales")

# Keep only real sales rows (drops the TOTAL row and the note at the bottom)
df = df[df["Sale ID"].astype(str).str.startswith("S")].reset_index(drop=True)
df["Date"] = pd.to_datetime(df["Date"])

records = []
for _, r in df.iterrows():
    sale, lst = float(r["Sale Price ($)"]), float(r["List Price ($)"])
    profit = float(r["Gross Profit ($)"])
    records.append({
        "id": str(r["Sale ID"]),
        "date": r["Date"].strftime("%Y-%m-%d"),
        "ym": int(r["Date"].year * 100 + r["Date"].month),
        "ml": r["Date"].strftime("%b %y"),
        "person": str(r["Salesperson"]),
        "make": str(r["Make"]),
        "model": str(r["Model"]),
        "vehicle": f'{r["Make"]} {r["Model"]}',
        "type": str(r["Type"]),
        "pay": str(r["Payment"]),
        "cost": float(r["Dealer Cost ($)"]),
        "list": lst,
        "disc": float(r["Discount ($)"]),
        "sale": sale,
        "profit": profit,
        "margin": profit / sale * 100 if sale else 0.0,
        "discPct": float(r["Discount ($)"]) / lst * 100 if lst else 0.0,
    })

# "</" must not appear inside a <script> block
data_json = json.dumps(records, separators=(",", ":")).replace("</", "<\\/")

# ----------------------------------------------------------------------------
# 2. THE DASHBOARD PAGE (HTML + CSS + JavaScript)
# ----------------------------------------------------------------------------
PAGE = r"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Car Dealer Sales - Interactive Dashboard</title>
<style>
  :root { --ink:#1f2937; --mute:#6b7280; --brand:#1f3864; --accent:#2563eb; --line:#e5e7eb; }
  * { box-sizing: border-box; }
  body { font-family: -apple-system, "Segoe UI", Roboto, Arial, sans-serif; margin:0;
         background:#f3f5f9; color:var(--ink); line-height:1.45; }
  header { background:var(--brand); color:#fff; padding:24px 32px 18px; }
  header h1 { margin:0 0 4px; font-size:25px; }
  header p { margin:0; opacity:.85; font-size:14px; }
  main { max-width:1300px; margin:0 auto; padding:18px 20px 90px; }
  h2 { border-left:5px solid var(--accent); padding-left:10px; margin:30px 0 12px; }
  h3 { margin:20px 0 8px; }
  h4 { margin:0 0 6px; font-size:16px; }
  .note { margin:0 0 8px; font-size:13px; color:var(--mute); }
  .panel { background:#fff; border-radius:10px; padding:14px 16px; box-shadow:0 1px 3px rgba(0,0,0,.08); }
  .filters { display:grid; grid-template-columns:repeat(auto-fit,minmax(260px,1fr)); gap:14px 22px; }
  .fgroup label { display:block; font-size:12px; font-weight:600; color:var(--mute);
                  text-transform:uppercase; letter-spacing:.04em; margin-bottom:5px; }
  .chips { display:flex; flex-wrap:wrap; gap:6px; }
  .chip { border:1px solid #cbd5e1; background:#fff; border-radius:999px; padding:3px 11px;
          font-size:13px; cursor:pointer; color:var(--ink); }
  .chip:hover { border-color:var(--accent); }
  .chip.on { background:var(--accent); border-color:var(--accent); color:#fff; }
  input[type=date], select, button.btn { font:inherit; font-size:13px; padding:4px 8px; border:1px solid #cbd5e1;
          border-radius:6px; background:#fff; color:var(--ink); }
  button.btn { cursor:pointer; margin-right:6px; }
  button.btn:hover { border-color:var(--accent); color:var(--accent); }
  input[type=range] { width:100%; margin:0; }
  .kpis { display:grid; grid-template-columns:repeat(auto-fit,minmax(170px,1fr)); gap:12px; }
  .kpi { background:#fff; border-radius:10px; padding:12px 16px; box-shadow:0 1px 3px rgba(0,0,0,.08); }
  .kpi span { display:block; font-size:12px; color:var(--mute); text-transform:uppercase; letter-spacing:.04em; }
  .kpi b { font-size:22px; }
  .grid { display:grid; grid-template-columns:repeat(auto-fit,minmax(480px,1fr)); gap:18px; }
  .card { background:#fff; border-radius:10px; padding:14px 16px; box-shadow:0 1px 3px rgba(0,0,0,.08); min-width:0; }
  .controls { display:flex; flex-wrap:wrap; gap:8px 14px; align-items:center; margin:4px 0 8px;
              font-size:13px; color:var(--mute); }
  .controls label { display:inline-flex; gap:5px; align-items:center; }
  .chart svg { display:block; max-width:100%; }
  .table-wrap { overflow-x:auto; background:#fff; border-radius:10px; box-shadow:0 1px 3px rgba(0,0,0,.08); margin-bottom:10px; }
  table { border-collapse:collapse; width:100%; font-size:13px; }
  th { background:var(--brand); color:#fff; padding:7px 10px; text-align:right; white-space:nowrap; }
  td { padding:6px 10px; text-align:right; border-bottom:1px solid var(--line); white-space:nowrap; }
  th:first-child, td:first-child { text-align:left; }
  th.sortable { cursor:pointer; }
  tr.key td { background:#eef4ff; font-weight:600; }
  tbody tr:hover td { background:#f9fafb; }
  #tip { position:fixed; display:none; pointer-events:none; z-index:50; background:#111827; color:#fff;
         font-size:12.5px; padding:7px 10px; border-radius:6px; max-width:280px; box-shadow:0 4px 12px rgba(0,0,0,.25); }
  #pill { position:fixed; right:16px; bottom:16px; z-index:40; background:var(--brand); color:#fff;
          border-radius:999px; padding:8px 8px 8px 16px; font-size:13px; box-shadow:0 4px 14px rgba(0,0,0,.25); }
  #pill button { margin-left:10px; border:0; border-radius:999px; padding:5px 12px; cursor:pointer;
                 background:#fff; color:var(--brand); font-weight:600; }
  dl { margin:0; } dt { font-weight:600; margin-top:8px; } dd { margin:0; color:#4b5563; font-size:14px; }
</style>
</head>
<body>
<header>
  <h1>Car Dealer Sales - Interactive Dashboard</h1>
  <p>Source: __SOURCE__ &bull; change a filter, or click a bar / slice, and everything below updates</p>
</header>
<main>
  <section>
    <h2>Filters</h2>
    <div class="panel filters">
      <div class="fgroup"><label>Make</label><div class="chips" id="f-make"></div></div>
      <div class="fgroup"><label>Type</label><div class="chips" id="f-type"></div></div>
      <div class="fgroup"><label>Salesperson</label><div class="chips" id="f-person"></div></div>
      <div class="fgroup"><label>Payment</label><div class="chips" id="f-pay"></div></div>
      <div class="fgroup"><label>Date range</label>
        <input type="date" id="f-from"> to <input type="date" id="f-to"></div>
      <div class="fgroup"><label>Sale price: <span id="f-price-out"></span></label>
        <input type="range" id="f-pmin"><input type="range" id="f-pmax"></div>
      <div class="fgroup"><label>Actions</label>
        <button class="btn" id="f-reset">Reset filters</button><button class="btn" id="f-csv">Download filtered CSV</button></div>
    </div>
    <p class="note" style="margin-top:6px">No chip selected in a group = all values. Select several chips to compare them.</p>
  </section>

  <section id="summary">
    <h2>Key figures</h2>
    <div id="kpis" class="kpis"></div>
  </section>

  <section id="stats">
    <h2>Descriptive statistics</h2>
    <div id="stats-table"></div>
    <h3>Statistics by group</h3>
    <div class="controls">
      <label>Variable <select id="gs-var"></select></label>
      <label>Group by <select id="gs-dim"></select></label>
    </div>
    <div id="group-table"></div>
    <h3>Category breakdown (frequency and mode)</h3>
    <div class="controls"><label>Category <select id="fq-dim"></select></label></div>
    <p class="note" id="fq-mode"></p>
    <div id="freq-table"></div>
  </section>

  <section id="charts">
    <h2>Charts</h2>
    <p class="note">Hover for exact values &bull; click a bar, column or slice to filter &bull; use each chart's dropdowns to change what it shows.</p>
    <div class="grid">
      <div class="card" data-redraw="bar">
        <h4>Bar chart / horizontal bar / Pareto</h4>
        <div class="controls">
          <label>Group by <select id="bar-dim"></select></label>
          <label>Metric <select id="bar-met"></select></label>
          <label>Direction <select id="bar-orient"><option value="v">Vertical</option><option value="h">Horizontal</option></select></label>
          <label><input type="checkbox" id="bar-pareto"> Pareto line</label>
        </div>
        <div id="bar-chart" class="chart"></div>
      </div>

      <div class="card" data-redraw="line">
        <h4>Line chart / area chart (by month)</h4>
        <div class="controls">
          <label>Metric <select id="line-met"></select></label>
          <label><input type="checkbox" id="line-cum"> Cumulative</label>
          <label><input type="checkbox" id="line-area"> Fill area</label>
        </div>
        <p class="note" id="line-note"></p>
        <div id="line-chart" class="chart"></div>
      </div>

      <div class="card" data-redraw="hist">
        <h4>Histogram</h4>
        <div class="controls">
          <label>Variable <select id="hist-var"></select></label>
          <label>Bins <input type="range" id="hist-bins" min="3" max="30" value="10"> <output id="hist-bins-out"></output></label>
        </div>
        <div id="hist-chart" class="chart"></div>
      </div>

      <div class="card" data-redraw="pie">
        <h4>Pie chart / donut chart</h4>
        <div class="controls">
          <label>Group by <select id="pie-dim"></select></label>
          <label>Metric <select id="pie-met"></select></label>
          <label><input type="checkbox" id="pie-donut"> Donut</label>
        </div>
        <div id="pie-chart" class="chart"></div>
      </div>

      <div class="card" data-redraw="grp">
        <h4>Grouped column chart</h4>
        <div class="controls">
          <label>X axis <select id="grp-dim"></select></label>
          <label>Split by <select id="grp-split"></select></label>
          <label>Metric <select id="grp-met"></select></label>
          <label>Style <select id="grp-mode"><option value="grouped">Grouped</option><option value="stacked">Stacked</option><option value="percent">100% stacked</option></select></label>
        </div>
        <p class="note" id="grp-note"></p>
        <div id="grp-chart" class="chart"></div>
      </div>

      <div class="card" data-redraw="stk">
        <h4>Stacked column chart</h4>
        <div class="controls">
          <label>X axis <select id="stk-dim"></select></label>
          <label>Split by <select id="stk-split"></select></label>
          <label>Metric <select id="stk-met"></select></label>
          <label>Style <select id="stk-mode"><option value="grouped">Grouped</option><option value="stacked">Stacked</option><option value="percent">100% stacked</option></select></label>
        </div>
        <p class="note" id="stk-note"></p>
        <div id="stk-chart" class="chart"></div>
      </div>

      <div class="card" data-redraw="sc">
        <h4>Scatter plot / bubble chart</h4>
        <div class="controls">
          <label>X <select id="sc-x"></select></label>
          <label>Y <select id="sc-y"></select></label>
          <label>Colour by <select id="sc-color"></select></label>
          <label>Bubble size <select id="sc-size"></select></label>
          <label><input type="checkbox" id="sc-trend" checked> Trend line</label>
        </div>
        <div id="sc-chart" class="chart"></div>
      </div>

      <div class="card" data-redraw="box">
        <h4>Box plot</h4>
        <div class="controls">
          <label>Variable <select id="box-var"></select></label>
          <label>Group by <select id="box-dim"></select></label>
        </div>
        <p class="note">Box = Q1 to Q3 (IQR), line = median, diamond = mean, whiskers = 1.5 x IQR, dots = outliers.</p>
        <div id="box-chart" class="chart"></div>
      </div>

      <div class="card" data-redraw="heat">
        <h4>Correlation heatmap</h4>
        <p class="note">+1 = move together, -1 = move in opposite directions, 0 = no linear relationship.</p>
        <div id="heat-chart" class="chart"></div>
      </div>
    </div>
  </section>

  <section id="data">
    <h2>Sales records</h2>
    <p class="note" id="table-note">Click a column heading to sort.</p>
    <div id="data-table"></div>
  </section>

  <section id="glossary">
    <h2>Glossary</h2>
    <div class="panel"><dl>
      <dt>Mean / Median / Mode</dt><dd>Average, middle value and most frequent value. "No mode" means every value appears once.</dd>
      <dt>Range</dt><dd>Maximum minus minimum.</dd>
      <dt>Q1, Q3 and IQR</dt><dd>25th and 75th percentiles; IQR = Q3 - Q1 is the spread of the middle 50% of the data.</dd>
      <dt>Standard deviation / Variance</dt><dd>How far values typically sit from the mean (variance is the square of the standard deviation).</dd>
      <dt>Coefficient of variation</dt><dd>Standard deviation as a percentage of the mean; compares spread across variables.</dd>
      <dt>Skewness / Kurtosis</dt><dd>Skewness &gt; 0: long tail on the high side. Excess kurtosis &gt; 0: heavier tails than a normal distribution.</dd>
      <dt>Outlier (1.5 x IQR rule)</dt><dd>A value below Q1 - 1.5 x IQR or above Q3 + 1.5 x IQR.</dd>
    </dl></div>
  </section>
</main>

<div id="pill"><span id="pill-text"></span><button id="pill-reset">Reset</button></div>
<div id="tip"></div>

<script>
"use strict";
const DATA = __DATA__;
const PALETTE = ["#2563eb","#f97316","#10b981","#a855f7","#ef4444","#06b6d4","#eab308","#ec4899"];

/* ------------------------------------------------------------------ definitions */
const VARS = {
  cost:    {label:"Dealer cost ($)",  short:"Dealer cost", money:true},
  list:    {label:"List price ($)",   short:"List price",  money:true},
  disc:    {label:"Discount ($)",     short:"Discount",    money:true},
  sale:    {label:"Sale price ($)",   short:"Sale price",  money:true},
  profit:  {label:"Gross profit ($)", short:"Gross profit",money:true},
  margin:  {label:"Margin (%)",       short:"Margin %",    money:false},
  discPct: {label:"Discount (%)",     short:"Discount %",  money:false}
};
const VAR_KEYS = Object.keys(VARS);
const DIMS = {
  make:    {label:"Make",                   get:r=>r.make},
  type:    {label:"Type (new / used)",      get:r=>r.type},
  person:  {label:"Salesperson",            get:r=>r.person},
  pay:     {label:"Payment method",         get:r=>r.pay},
  vehicle: {label:"Vehicle (make + model)", get:r=>r.vehicle},
  month:   {label:"Month",                  get:r=>r.ml, order:r=>r.ym}
};
const FILTER_DIMS = ["make","type","person","pay"];

/* ------------------------------------------------------------------ helpers */
const $ = id => document.getElementById(id);
const val = id => $(id).value;
const chk = id => $(id).checked;
const esc = s => String(s).replace(/[&<>"']/g, c => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
const short = (s,n=14) => { s = String(s); return s.length > n ? s.slice(0,n-1) + "\u2026" : s; };
const sum = a => a.reduce((x,y)=>x+y, 0);
const mean = a => a.length ? sum(a)/a.length : NaN;
const minOf = a => a.reduce((x,y)=>y<x?y:x, Infinity);
const maxOf = a => a.reduce((x,y)=>y>x?y:x, -Infinity);
const fmtInt = v => Number.isFinite(v) ? Math.round(v).toLocaleString("en-US") : "-";
const fmt2 = v => Number.isFinite(v) ? v.toLocaleString("en-US",{minimumFractionDigits:2,maximumFractionDigits:2}) : "-";
const fmtMoney = v => Number.isFinite(v) ? (v<0?"-":"") + "$" + Math.round(Math.abs(v)).toLocaleString("en-US") : "-";
const fmtMoneyShort = v => {
  if (!Number.isFinite(v)) return "-";
  const a = Math.abs(v), s = v<0 ? "-" : "";
  if (a >= 1e6) return s + "$" + (a/1e6).toFixed(2) + "M";
  if (a >= 1e4) return s + "$" + Math.round(a/1e3) + "K";
  if (a >= 1e3) return s + "$" + (a/1e3).toFixed(1) + "K";
  return s + "$" + Math.round(a);
};
const fmtPct = v => Number.isFinite(v) ? (+v.toFixed(2)) + "%" : "-";
const vfmt = k => VARS[k].money ? fmtMoneyShort : fmtPct;
const vfull = k => VARS[k].money ? fmtMoney : fmtPct;

const METRICS = {
  units:     {label:"Units sold",           f:rows=>rows.length,                         fmt:fmtInt,        full:fmtInt},
  sale:      {label:"Revenue",              f:rows=>sum(rows.map(r=>r.sale)),            fmt:fmtMoneyShort, full:fmtMoney},
  profit:    {label:"Gross profit",         f:rows=>sum(rows.map(r=>r.profit)),          fmt:fmtMoneyShort, full:fmtMoney},
  avgSale:   {label:"Average sale price",   f:rows=>mean(rows.map(r=>r.sale)),           fmt:fmtMoneyShort, full:fmtMoney},
  avgProfit: {label:"Average gross profit", f:rows=>mean(rows.map(r=>r.profit)),         fmt:fmtMoneyShort, full:fmtMoney},
  margin:    {label:"Margin (%)",           f:rows=>{const s=sum(rows.map(r=>r.sale)); return s ? sum(rows.map(r=>r.profit))/s*100 : NaN;},
                                           fmt:fmtPct,            full:fmtPct}
};
const ADDITIVE = ["units","sale","profit"];

function groupBy(rows, dim) {
  const d = DIMS[dim], m = new Map();
  rows.forEach(r => {
    const k = d.get(r);
    if (!m.has(k)) m.set(k, {key:k, label:k, rows:[], ord: d.order ? d.order(r) : 0});
    m.get(k).rows.push(r);
  });
  const arr = [...m.values()];
  arr.sort(d.order ? (a,b)=>a.ord-b.ord : (a,b)=>String(a.label).localeCompare(String(b.label)));
  return arr;
}

/* ------------------------------------------------------------------ statistics */
const STAT_ROWS = ["Count","Mean","Median","Mode","Minimum","Q1 (25th percentile)","Q3 (75th percentile)","Maximum",
  "Range (Max - Min)","Interquartile range (IQR)","Standard deviation","Variance","Coefficient of variation (%)",
  "Standard error of mean","Skewness","Kurtosis (excess)","Outliers (1.5 x IQR rule)"];
const KEY_STATS = new Set(["Mean","Median","Mode","Range (Max - Min)","Interquartile range (IQR)","Standard deviation"]);

function quantile(s, p) {            // s must be sorted; linear interpolation (same as pandas)
  const n = s.length;
  if (!n) return NaN;
  const h = (n-1)*p, lo = Math.floor(h), hi = Math.ceil(h);
  return s[lo] + (h-lo)*(s[hi]-s[lo]);
}
function describe(vals) {
  const v = vals.filter(Number.isFinite), n = v.length, s = [...v].sort((a,b)=>a-b);
  if (!n) { const o = {}; STAT_ROWS.forEach(k => o[k] = NaN); o.Count = 0; o["Outliers (1.5 x IQR rule)"] = 0; o.Mode = "-"; return o; }
  const m = mean(v), q1 = quantile(s,.25), med = quantile(s,.5), q3 = quantile(s,.75), iqr = q3-q1;
  const dev = v.map(x=>x-m), ss = sum(dev.map(d=>d*d));
  const variance = n>1 ? ss/(n-1) : NaN, sd = Math.sqrt(variance);
  const m2 = ss/n, m3 = sum(dev.map(d=>d*d*d))/n, m4 = sum(dev.map(d=>d*d*d*d))/n;
  const skew = (n>2 && m2>0) ? Math.sqrt(n*(n-1))/(n-2) * m3/Math.pow(m2,1.5) : NaN;
  const kurt = (n>3 && m2>0) ? (n-1)/((n-2)*(n-3)) * ((n+1)*(m4/(m2*m2)-3) + 6) : NaN;
  const counts = new Map();
  v.forEach(x => { const k = x.toFixed(2); counts.set(k, (counts.get(k)||0)+1); });
  const mx = maxOf([...counts.values()]);
  let mode = "No mode";
  if (mx > 1) {
    const ms = [...counts].filter(e=>e[1]===mx).map(e=>+e[0]).sort((a,b)=>a-b);
    mode = ms.slice(0,3).map(fmt2).join(", ") + (ms.length>3 ? " ..." : "");
  }
  return {
    "Count":n, "Mean":m, "Median":med, "Mode":mode, "Minimum":s[0], "Q1 (25th percentile)":q1,
    "Q3 (75th percentile)":q3, "Maximum":s[n-1], "Range (Max - Min)":s[n-1]-s[0],
    "Interquartile range (IQR)":iqr, "Standard deviation":sd, "Variance":variance,
    "Coefficient of variation (%)": m ? sd/m*100 : NaN, "Standard error of mean": sd/Math.sqrt(n),
    "Skewness":skew, "Kurtosis (excess)":kurt,
    "Outliers (1.5 x IQR rule)": v.filter(x => x < q1-1.5*iqr || x > q3+1.5*iqr).length
  };
}
function corr(xs, ys) {
  const n = xs.length;
  if (n < 2) return NaN;
  const mx = mean(xs), my = mean(ys);
  let sxy = 0, sxx = 0, syy = 0;
  for (let i=0; i<n; i++) { const dx = xs[i]-mx, dy = ys[i]-my; sxy += dx*dy; sxx += dx*dx; syy += dy*dy; }
  return (sxx>0 && syy>0) ? sxy/Math.sqrt(sxx*syy) : NaN;
}

/* ------------------------------------------------------------------ state and filtering */
const ALL_DATES = DATA.map(r=>r.date).sort();
const MIN_DATE = ALL_DATES[0], MAX_DATE = ALL_DATES[ALL_DATES.length-1];
const MIN_SALE = Math.floor(minOf(DATA.map(r=>r.sale))/500)*500;
const MAX_SALE = Math.ceil(maxOf(DATA.map(r=>r.sale))/500)*500;
const state = {sel:{make:new Set(),type:new Set(),person:new Set(),pay:new Set()},
               from:MIN_DATE, to:MAX_DATE, pmin:MIN_SALE, pmax:MAX_SALE, sort:{key:"date",dir:1}};
let ROWS = DATA;
const ALL_MONTHS = (() => { const m = new Map(); DATA.forEach(r=>m.set(r.ym,r.ml));
  return [...m].sort((a,b)=>a[0]-b[0]).map(e=>({ym:e[0], ml:e[1]})); })();

function filtered() {
  return DATA.filter(r =>
    FILTER_DIMS.every(d => !state.sel[d].size || state.sel[d].has(DIMS[d].get(r))) &&
    r.date >= state.from && r.date <= state.to && r.sale >= state.pmin && r.sale <= state.pmax);
}
function toggleFilter(dim, key) {
  if (!FILTER_DIMS.includes(dim)) return;
  const s = state.sel[dim];
  if (s.size === 1 && s.has(key)) s.clear(); else { s.clear(); s.add(key); }
  syncFilterUI(); render();
}

/* ------------------------------------------------------------------ tooltip */
const tip = $("tip");
function moveTip(ev) {
  const pad = 14; let x = ev.clientX + pad, y = ev.clientY + pad;
  const w = tip.offsetWidth, h = tip.offsetHeight;
  if (x + w > innerWidth - 8) x = ev.clientX - w - pad;
  if (y + h > innerHeight - 8) y = ev.clientY - h - pad;
  tip.style.left = Math.max(4,x) + "px"; tip.style.top = Math.max(4,y) + "px";
}
function hover(node, htmlFn) {
  node.addEventListener("mouseenter", e => { tip.innerHTML = htmlFn(); tip.style.display = "block"; moveTip(e); });
  node.addEventListener("mousemove", moveTip);
  node.addEventListener("mouseleave", () => { tip.style.display = "none"; });
}

/* ------------------------------------------------------------------ svg helpers */
const NS = "http://www.w3.org/2000/svg";
function S(tag, attrs, parent) {
  const e = document.createElementNS(NS, tag);
  for (const k in attrs) if (attrs[k] != null) e.setAttribute(k, attrs[k]);
  if (parent) parent.appendChild(e);
  return e;
}
function T(parent, x, y, text, attrs) {
  const t = S("text", Object.assign({x:x, y:y}, attrs||{}), parent);
  t.textContent = text;
  return t;
}
function canvas(id, height) {
  const box = $(id); box.innerHTML = "";
  const W = Math.max(320, box.clientWidth || 600), H = height || 360;
  const svg = S("svg", {width:W, height:H, viewBox:"0 0 "+W+" "+H}, box);
  return {box:box, svg:svg, W:W, H:H};
}
function emptyMsg(c) { T(c.svg, c.W/2, c.H/2, "No data for the current filters", {"text-anchor":"middle", fill:"#6b7280"}); }
const lin = (d0,d1,r0,r1) => v => d1===d0 ? (r0+r1)/2 : r0 + (v-d0)/(d1-d0)*(r1-r0);
function niceTicks(min, max, count) {
  count = count || 5;
  if (min === max) { if (min === 0) max = 1; else { const d = Math.abs(min)*0.1; min -= d; max += d; } }
  const raw = (max-min)/count, mag = Math.pow(10, Math.floor(Math.log10(raw))), norm = raw/mag;
  const step = (norm<1.5 ? 1 : norm<3 ? 2 : norm<7 ? 5 : 10) * mag;
  const lo = Math.floor(min/step + 1e-9)*step, hi = Math.ceil(max/step - 1e-9)*step, ticks = [];
  for (let i=0; ; i++) { const v = lo + i*step; if (v > hi + step*1e-9) break; ticks.push(+v.toFixed(10)); }
  return {ticks:ticks, lo:lo, hi:hi};
}
const GRID = "#e5e7eb", AXIS = "#9ca3af", TXT = "#6b7280";
function yAxis(c, m, sc, ticks, fmt, label) {
  ticks.forEach(t => {
    const y = sc(t);
    S("line", {x1:m.l, x2:c.W-m.r, y1:y, y2:y, stroke:GRID}, c.svg);
    T(c.svg, m.l-8, y+4, fmt(t), {"text-anchor":"end", "font-size":11, fill:TXT});
  });
  if (label) { const cy = (m.t + c.H - m.b)/2;
    T(c.svg, 13, cy, label, {transform:"rotate(-90 13 "+cy+")", "text-anchor":"middle", "font-size":11, fill:TXT}); }
}
function xAxisLine(c, m) { S("line", {x1:m.l, x2:c.W-m.r, y1:c.H-m.b, y2:c.H-m.b, stroke:AXIS}, c.svg); }
function xLabel(c, x, y, text, rot) {
  T(c.svg, x, y, short(text,16), {"text-anchor": rot ? "end" : "middle", "font-size":11, fill:"#374151",
    transform: rot ? "rotate(-35 "+x+" "+y+")" : null});
}
function legend(c, items, x, y) {
  let cx = x;
  items.forEach(it => {
    S("rect", {x:cx, y:y-9, width:11, height:11, fill:it.color, rx:2}, c.svg);
    const t = T(c.svg, cx+16, y, short(it.label,18), {"font-size":11.5, fill:"#374151"});
    cx += 16 + Math.max(24, short(it.label,18).length*6.6) + 12;
  });
}
function clickable(node, dim, key) {
  if (!FILTER_DIMS.includes(dim)) return;
  node.style.cursor = "pointer";
  node.addEventListener("click", () => toggleFilter(dim, key));
  if (state.sel[dim].has(key)) { node.setAttribute("stroke","#111827"); node.setAttribute("stroke-width",2); }
}

/* ------------------------------------------------------------------ KPI and tables */
function tableHTML(headers, rows, keyRows) {
  return '<div class="table-wrap"><table><thead><tr>' + headers.map(h=>"<th>"+esc(h)+"</th>").join("") +
    "</tr></thead><tbody>" +
    rows.map(r => "<tr" + (keyRows && keyRows.has(r[0]) ? ' class="key"' : "") + ">" +
      r.map(c=>"<td>"+esc(c)+"</td>").join("") + "</tr>").join("") + "</tbody></table></div>";
}
function statCell(name, v) {
  if (typeof v === "string") return v;
  return (name === "Count" || name.indexOf("Outliers") === 0) ? fmtInt(v) : fmt2(v);
}
function renderKPIs() {
  const s = ROWS.map(r=>r.sale), p = ROWS.map(r=>r.profit), rev = sum(s), pr = sum(p);
  const items = [["Cars sold", fmtInt(ROWS.length)], ["Total revenue", fmtMoney(rev)], ["Total gross profit", fmtMoney(pr)],
    ["Overall margin", rev ? (pr/rev*100).toFixed(1)+"%" : "-"], ["Average sale price", fmtMoney(mean(s))],
    ["Median sale price", fmtMoney(quantile([...s].sort((a,b)=>a-b), .5))]];
  $("kpis").innerHTML = items.map(i => '<div class="kpi"><span>'+i[0]+"</span><b>"+i[1]+"</b></div>").join("");
  $("pill-text").textContent = "Showing " + fmtInt(ROWS.length) + " of " + fmtInt(DATA.length) + " sales";
}
function renderStats() {
  const d = {}; VAR_KEYS.forEach(k => d[k] = describe(ROWS.map(r=>r[k])));
  const rows = STAT_ROWS.map(st => [st].concat(VAR_KEYS.map(k => statCell(st, d[k][st]))));
  $("stats-table").innerHTML = tableHTML(["Statistic"].concat(VAR_KEYS.map(k=>VARS[k].label)), rows, KEY_STATS);
}
function renderGroupTable() {
  const v = val("gs-var"), dim = val("gs-dim");
  const cols = ["Count","Mean","Median","Standard deviation","Minimum","Q1 (25th percentile)","Q3 (75th percentile)",
    "Maximum","Range (Max - Min)","Interquartile range (IQR)"];
  const rows = groupBy(ROWS, dim).map(g => { const d = describe(g.rows.map(r=>r[v]));
    return [g.label].concat(cols.map(c => statCell(c, d[c]))); });
  $("group-table").innerHTML = rows.length ?
    tableHTML([DIMS[dim].label,"Count","Mean","Median","Std dev","Min","Q1","Q3","Max","Range","IQR"], rows) :
    '<p class="note">No data for the current filters.</p>';
}
function renderFreq() {
  const dim = val("fq-dim");
  const gs = groupBy(ROWS, dim).sort((a,b)=>b.rows.length-a.rows.length), total = ROWS.length;
  if (!gs.length) { $("fq-mode").textContent = ""; $("freq-table").innerHTML = '<p class="note">No data for the current filters.</p>'; return; }
  const top = gs[0].rows.length;
  $("fq-mode").innerHTML = "Mode (most frequent): <b>" + esc(gs.filter(g=>g.rows.length===top).map(g=>g.label).join(", ")) + "</b>";
  const rows = gs.map(g => [g.label, fmtInt(g.rows.length), (g.rows.length/total*100).toFixed(1)+"%",
    fmtMoney(sum(g.rows.map(r=>r.sale))), fmtMoney(mean(g.rows.map(r=>r.sale))), fmtMoney(mean(g.rows.map(r=>r.profit)))]);
  $("freq-table").innerHTML = tableHTML([DIMS[dim].label,"Count","Share","Revenue","Avg sale price","Avg profit"], rows);
}
const TABLE_COLS = [["id","Sale ID"],["date","Date"],["person","Salesperson"],["make","Make"],["model","Model"],["type","Type"],
  ["cost","Dealer cost"],["list","List price"],["disc","Discount"],["sale","Sale price"],["profit","Gross profit"],["margin","Margin %"],["pay","Payment"]];
function renderTable() {
  const k = state.sort.key, dir = state.sort.dir;
  const rows = [...ROWS].sort((a,b) => (a[k]<b[k] ? -1 : a[k]>b[k] ? 1 : 0) * dir);
  const shown = rows.slice(0, 300);
  $("table-note").textContent = "Click a column heading to sort." + (rows.length > shown.length ? " Showing the first " + shown.length + " rows." : "");
  const money = new Set(["cost","list","disc","sale","profit"]);
  $("data-table").innerHTML = '<div class="table-wrap" style="max-height:420px;overflow:auto"><table><thead><tr>' +
    TABLE_COLS.map(c => '<th class="sortable" data-k="'+c[0]+'">'+c[1]+(c[0]===k ? (dir>0?" \u25B2":" \u25BC") : "")+"</th>").join("") +
    "</tr></thead><tbody>" + shown.map(r => "<tr>" + TABLE_COLS.map(c => {
      const v = r[c[0]]; return "<td>" + esc(money.has(c[0]) ? fmtMoney(v) : c[0]==="margin" ? v.toFixed(1)+"%" : v) + "</td>"; }).join("") + "</tr>").join("") +
    "</tbody></table></div>";
  document.querySelectorAll("#data-table th.sortable").forEach(th => th.addEventListener("click", () => {
    const key = th.dataset.k;
    if (state.sort.key === key) state.sort.dir *= -1; else state.sort = {key:key, dir:1};
    renderTable();
  }));
}

/* ------------------------------------------------------------------ charts */
function drawBar() {
  const dim = val("bar-dim"), met = val("bar-met"), horiz = val("bar-orient") === "h", M = METRICS[met];
  const par = chk("bar-pareto") && ADDITIVE.includes(met) && !horiz && dim !== "month";
  let items = groupBy(ROWS, dim).map(g => ({key:g.key, label:g.label, value:M.f(g.rows)})).filter(i => Number.isFinite(i.value));
  if (dim !== "month") items.sort((a,b) => b.value - a.value);
  const c = canvas("bar-chart", horiz ? Math.max(260, 50 + items.length*30) : 360);
  if (!items.length) return emptyMsg(c);
  const vals = items.map(i=>i.value), nt = niceTicks(Math.min(0, minOf(vals)), Math.max(0, maxOf(vals)));
  const decorate = (rect, it) => {
    hover(rect, () => "<b>"+esc(it.label)+"</b><br>"+M.label+": "+M.full(it.value));
    clickable(rect, dim, it.key);
  };
  if (!horiz) {
    const rot = items.length > 7, m = {l:64, r:par?54:16, t:26, b:rot?74:44};
    const y = lin(nt.lo, nt.hi, c.H-m.b, m.t);
    yAxis(c, m, y, nt.ticks, M.fmt, M.label);
    const bw = (c.W-m.l-m.r)/items.length, barW = Math.min(bw*0.7, 72), xc = i => m.l + bw*(i+0.5);
    items.forEach((it,i) => {
      const y0 = y(0), y1 = y(it.value);
      const r = S("rect", {x:xc(i)-barW/2, y:Math.min(y0,y1), width:barW, height:Math.max(1,Math.abs(y0-y1)), fill:PALETTE[0], rx:2}, c.svg);
      decorate(r, it);
      if (items.length <= 16) T(c.svg, xc(i), Math.min(y0,y1)-5, M.fmt(it.value), {"text-anchor":"middle","font-size":11,fill:"#374151"});
      xLabel(c, xc(i), c.H-m.b+16, it.label, rot);
    });
    xAxisLine(c, m);
    if (par) {
      const total = sum(vals), yr = lin(0, 100, c.H-m.b, m.t); let run = 0;
      [0,20,40,60,80,100].forEach(t => T(c.svg, c.W-m.r+8, yr(t)+4, t+"%", {"font-size":11, fill:"#ef4444"}));
      S("line", {x1:m.l, x2:c.W-m.r, y1:yr(80), y2:yr(80), stroke:"#9ca3af", "stroke-dasharray":"4 3"}, c.svg);
      const pts = items.map((it,i) => { run += it.value; return {x:xc(i), y:yr(run/total*100), p:run/total*100, it:it}; });
      S("polyline", {points:pts.map(p=>p.x+","+p.y).join(" "), fill:"none", stroke:"#ef4444", "stroke-width":2}, c.svg);
      pts.forEach(p => { const dot = S("circle", {cx:p.x, cy:p.y, r:4, fill:"#ef4444"}, c.svg);
        hover(dot, () => "<b>"+esc(p.it.label)+"</b><br>Cumulative share: "+p.p.toFixed(1)+"%"); });
    }
  } else {
    const lw = Math.min(160, maxOf(items.map(i => short(i.label,22).length))*6.4 + 16);
    const m = {l:lw, r:64, t:12, b:34}, x = lin(nt.lo, nt.hi, m.l, c.W-m.r);
    nt.ticks.forEach(t => {
      S("line", {x1:x(t), x2:x(t), y1:m.t, y2:c.H-m.b, stroke:GRID}, c.svg);
      T(c.svg, x(t), c.H-m.b+16, M.fmt(t), {"text-anchor":"middle","font-size":11,fill:TXT});
    });
    const bh = (c.H-m.t-m.b)/items.length, barH = Math.min(bh*0.7, 26);
    items.forEach((it,i) => {
      const cy = m.t + bh*(i+0.5), x0 = x(0), x1 = x(it.value);
      const r = S("rect", {x:Math.min(x0,x1), y:cy-barH/2, width:Math.max(1,Math.abs(x1-x0)), height:barH, fill:PALETTE[2], rx:2}, c.svg);
      decorate(r, it);
      T(c.svg, m.l-8, cy+4, short(it.label,22), {"text-anchor":"end","font-size":11.5,fill:"#374151"});
      T(c.svg, Math.max(x0,x1)+6, cy+4, M.fmt(it.value), {"font-size":11,fill:"#374151"});
    });
    S("line", {x1:x(0), x2:x(0), y1:m.t, y2:c.H-m.b, stroke:AXIS}, c.svg);
  }
}

function drawLine() {
  const met = val("line-met"), M = METRICS[met], additive = ADDITIVE.includes(met);
  const cum = chk("line-cum") && additive, area = chk("line-area");
  $("line-note").textContent = (chk("line-cum") && !additive) ? "Cumulative only applies to units, revenue and profit." : "";
  let run = 0;
  const pts = ALL_MONTHS.map(mo => {
    let v = M.f(ROWS.filter(r => r.ym === mo.ym));
    if (!Number.isFinite(v) && additive) v = 0;
    if (cum) { run += v; v = run; }
    return {label:mo.ml, v:v};
  });
  const c = canvas("line-chart", 360), fin = pts.filter(p => Number.isFinite(p.v));
  if (!ROWS.length || !fin.length) return emptyMsg(c);
  const vals = fin.map(p=>p.v), base0 = additive || area;
  const nt = niceTicks(base0 ? Math.min(0, minOf(vals)) : minOf(vals), maxOf(vals));
  const m = {l:64, r:20, t:20, b:44}, y = lin(nt.lo, nt.hi, c.H-m.b, m.t);
  const xc = i => pts.length === 1 ? (m.l + c.W - m.r)/2 : m.l + 20 + (c.W-m.l-m.r-40)*i/(pts.length-1);
  yAxis(c, m, y, nt.ticks, M.fmt, M.label + (cum ? " (cumulative)" : ""));
  const segs = []; let cur = [];
  pts.forEach((p,i) => { if (Number.isFinite(p.v)) cur.push([xc(i), y(p.v)]); else { if (cur.length) segs.push(cur); cur = []; } });
  if (cur.length) segs.push(cur);
  segs.forEach(sg => {
    if (area) S("path", {d:"M"+sg[0][0]+","+y(Math.max(nt.lo,0)) + sg.map(p=>" L"+p[0]+","+p[1]).join("") + " L"+sg[sg.length-1][0]+","+y(Math.max(nt.lo,0))+" Z",
      fill:PALETTE[0], "fill-opacity":0.18}, c.svg);
    S("path", {d:sg.map((p,i)=>(i?"L":"M")+p[0]+","+p[1]).join(" "), fill:"none", stroke:PALETTE[0], "stroke-width":2.5}, c.svg);
  });
  const step = pts.length > 14 ? 2 : 1;
  pts.forEach((p,i) => {
    if (i % step === 0) xLabel(c, xc(i), c.H-m.b+16, p.label, pts.length > 9);
    if (Number.isFinite(p.v)) { const dot = S("circle", {cx:xc(i), cy:y(p.v), r:4.5, fill:"#fff", stroke:PALETTE[0], "stroke-width":2}, c.svg);
      hover(dot, () => "<b>"+esc(p.label)+"</b><br>"+M.label+": "+M.full(p.v)); }
  });
  xAxisLine(c, m);
}

function drawHist() {
  const v = val("hist-var"), bins = +val("hist-bins"), xs = ROWS.map(r=>r[v]).filter(Number.isFinite);
  $("hist-bins-out").textContent = bins;
  const c = canvas("hist-chart", 360);
  if (!xs.length) return emptyMsg(c);
  let min = minOf(xs), max = maxOf(xs);
  if (min === max) { min -= 1; max += 1; }
  const w = (max-min)/bins, counts = new Array(bins).fill(0);
  xs.forEach(x => counts[Math.min(bins-1, Math.floor((x-min)/w))]++);
  const xt = niceTicks(min, max, 6), yt = niceTicks(0, maxOf(counts), 5), m = {l:54, r:16, t:42, b:44};
  const x = lin(xt.lo, xt.hi, m.l, c.W-m.r), y = lin(yt.lo, yt.hi, c.H-m.b, m.t), F = vfmt(v);
  yAxis(c, m, y, yt.ticks, fmtInt, "Number of sales");
  xt.ticks.forEach(t => T(c.svg, x(t), c.H-m.b+16, F(t), {"text-anchor":"middle","font-size":11,fill:TXT}));
  counts.forEach((n,i) => {
    const a = min + i*w, b = a + w, x0 = x(a), x1 = x(b);
    const r = S("rect", {x:x0+0.5, y:y(n), width:Math.max(1,x1-x0-1), height:y(0)-y(n), fill:PALETTE[i%2===0?0:5] === PALETTE[0] ? PALETTE[0] : PALETTE[0], rx:1}, c.svg);
    hover(r, () => "<b>"+vfull(v)(a)+" to "+vfull(v)(b)+"</b><br>"+n+" sale"+(n===1?"":"s"));
  });
  xAxisLine(c, m);
  const mu = mean(xs), md = quantile([...xs].sort((a,b)=>a-b), .5);
  S("line", {x1:x(mu), x2:x(mu), y1:m.t, y2:c.H-m.b, stroke:"#dc2626", "stroke-width":2, "stroke-dasharray":"6 4"}, c.svg);
  S("line", {x1:x(md), x2:x(md), y1:m.t, y2:c.H-m.b, stroke:"#111827", "stroke-width":2, "stroke-dasharray":"2 3"}, c.svg);
  T(c.svg, c.W-m.r, 14, "Mean " + vfull(v)(mu), {"text-anchor":"end","font-size":12,fill:"#dc2626"});
  T(c.svg, c.W-m.r, 30, "Median " + vfull(v)(md), {"text-anchor":"end","font-size":12,fill:"#111827"});
}

function arcPath(cx, cy, r0, r1, a0, a1) {
  const large = (a1-a0) > Math.PI ? 1 : 0, p = (r,a) => [cx + r*Math.cos(a), cy + r*Math.sin(a)];
  const A = p(r1,a0), B = p(r1,a1);
  if (r0 <= 0) return "M"+cx+","+cy+" L"+A[0]+","+A[1]+" A"+r1+","+r1+" 0 "+large+" 1 "+B[0]+","+B[1]+" Z";
  const C = p(r0,a1), D = p(r0,a0);
  return "M"+A[0]+","+A[1]+" A"+r1+","+r1+" 0 "+large+" 1 "+B[0]+","+B[1]+" L"+C[0]+","+C[1]+" A"+r0+","+r0+" 0 "+large+" 0 "+D[0]+","+D[1]+" Z";
}
function drawPie() {
  const dim = val("pie-dim"), met = val("pie-met"), donut = chk("pie-donut"), M = METRICS[met];
  const items = groupBy(ROWS, dim).map(g => ({key:g.key, label:g.label, value:M.f(g.rows)})).filter(i => Number.isFinite(i.value) && i.value > 0);
  items.sort((a,b) => b.value - a.value);
  const c = canvas("pie-chart", Math.max(340, 50 + items.length*24));
  if (!items.length) return emptyMsg(c);
  const total = sum(items.map(i=>i.value)), R = Math.max(60, Math.min((c.H-40)/2, (c.W-210)/2)), r0 = donut ? R*0.55 : 0;
  const cx = R + 24, cy = c.H/2;
  let a = -Math.PI/2;
  items.forEach((it,i) => {
    const frac = it.value/total, a1 = a + frac*2*Math.PI, col = PALETTE[i % PALETTE.length];
    let node;
    if (items.length === 1) node = donut ? S("circle", {cx:cx, cy:cy, r:(R+r0)/2, fill:"none", stroke:col, "stroke-width":R-r0}, c.svg)
                                         : S("circle", {cx:cx, cy:cy, r:R, fill:col, stroke:"#fff", "stroke-width":2}, c.svg);
    else node = S("path", {d:arcPath(cx,cy,r0,R,a,a1), fill:col, stroke:"#fff", "stroke-width":2}, c.svg);
    hover(node, () => "<b>"+esc(it.label)+"</b><br>"+M.label+": "+M.full(it.value)+"<br>"+(frac*100).toFixed(1)+"% of total");
    clickable(node, dim, it.key);
    if (frac >= 0.06) { const am = (a+a1)/2, rm = (R+r0)/2 + (donut?0:R*0.1);
      T(c.svg, cx+rm*Math.cos(am), cy+rm*Math.sin(am)+4, (frac*100).toFixed(1)+"%", {"text-anchor":"middle","font-size":12,fill:"#fff","font-weight":600,"pointer-events":"none"}); }
    a = a1;
  });
  if (donut) { T(c.svg, cx, cy-2, M.fmt(M.f(ROWS)), {"text-anchor":"middle","font-size":17,"font-weight":700,fill:"#111827"});
               T(c.svg, cx, cy+16, "total", {"text-anchor":"middle","font-size":11,fill:TXT}); }
  const lx = cx + R + 28;
  items.forEach((it,i) => {
    const ly = 28 + i*24;
    S("rect", {x:lx, y:ly-10, width:12, height:12, fill:PALETTE[i%PALETTE.length], rx:2}, c.svg);
    T(c.svg, lx+18, ly, short(it.label,22) + "  " + M.fmt(it.value), {"font-size":12, fill:"#374151"});
  });
}

function drawMulti(p) {
  const dim = val(p+"-dim"), split = val(p+"-split"), met = val(p+"-met"), M = METRICS[met], additive = ADDITIVE.includes(met);
  let mode = val(p+"-mode");
  $(p+"-note").textContent = (!additive && mode !== "grouped") ? "Stacked views need a total (units, revenue or profit), so Grouped is shown." : "";
  if (!additive) mode = "grouped";
  const c = canvas(p+"-chart", 380);
  if (!ROWS.length) return emptyMsg(c);
  const cats = groupBy(ROWS, dim);
  if (dim !== "month") cats.sort((a,b) => sum(b.rows.map(r=>r.sale)) - sum(a.rows.map(r=>r.sale)));
  const sers = groupBy(ROWS, split).map(g => g.label), getS = DIMS[split].get;
  const V = sers.map(s => cats.map(ct => { const v = M.f(ct.rows.filter(r => getS(r) === s)); return Number.isFinite(v) ? v : null; }));
  const tot = cats.map((ct,ci) => sum(sers.map((s,si) => V[si][ci] || 0)));
  let top;
  if (mode === "percent") top = 100;
  else if (mode === "stacked") top = maxOf(tot);
  else top = maxOf(V.map(row => maxOf(row.map(v => v === null ? -Infinity : v))));
  const bottom = mode === "grouped" ? Math.min(0, minOf(V.map(row => minOf(row.map(v => v === null ? Infinity : v))))) : 0;
  const nt = niceTicks(bottom, top), rot = cats.length > 6, m = {l:64, r:16, t:40, b:rot?74:44};
  const y = lin(nt.lo, nt.hi, c.H-m.b, m.t), fmtY = mode === "percent" ? (v => v+"%") : M.fmt;
  yAxis(c, m, y, nt.ticks, fmtY, mode === "percent" ? "Share of total" : M.label);
  legend(c, sers.map((s,i) => ({label:s, color:PALETTE[i%PALETTE.length]})), m.l, 16);
  const bw = (c.W-m.l-m.r)/cats.length, gw = bw*0.8;
  cats.forEach((ct,ci) => {
    let acc = 0;
    sers.forEach((s,si) => {
      const v = V[si][ci]; if (v === null) return;
      let x, w, y0, y1;
      if (mode === "grouped") { w = gw/sers.length; x = m.l + bw*ci + (bw-gw)/2 + si*w; y0 = y(0); y1 = y(v); }
      else { const val_ = mode === "percent" ? (tot[ci] ? v/tot[ci]*100 : 0) : v; w = gw; x = m.l + bw*ci + (bw-gw)/2; y0 = y(acc); acc += val_; y1 = y(acc); }
      const r = S("rect", {x:x, y:Math.min(y0,y1), width:Math.max(1,w-1), height:Math.max(0,Math.abs(y0-y1)), fill:PALETTE[si%PALETTE.length]}, c.svg);
      hover(r, () => "<b>"+esc(ct.label)+"</b><br>"+esc(s)+": "+M.full(v) + (mode!=="grouped" && tot[ci] ? "<br>"+(v/tot[ci]*100).toFixed(1)+"% of "+esc(ct.label)+" total" : ""));
      clickable(r, dim, ct.key);
      if (mode === "percent" && tot[ci] && v/tot[ci] >= 0.07 && sers.length*cats.length <= 40)
        T(c.svg, x+w/2, (y0+y1)/2+4, Math.round(v/tot[ci]*100)+"%", {"text-anchor":"middle","font-size":10.5,fill:"#fff","pointer-events":"none"});
    });
    xLabel(c, m.l + bw*(ci+0.5), c.H-m.b+16, ct.label, rot);
  });
  xAxisLine(c, m);
}

function drawScatter() {
  const xv = val("sc-x"), yv = val("sc-y"), cb = val("sc-color"), sb = val("sc-size"), trend = chk("sc-trend");
  const rows = ROWS.filter(r => Number.isFinite(r[xv]) && Number.isFinite(r[yv]));
  const c = canvas("sc-chart", 390);
  if (!rows.length) return emptyMsg(c);
  const m = {l:64, r:16, t:40, b:48}, xs = rows.map(r=>r[xv]), ys = rows.map(r=>r[yv]);
  const pad = (a,b) => { const p = (b-a)*0.05 || 1; return [a-p, b+p]; };
  const px = pad(minOf(xs), maxOf(xs)), py = pad(minOf(ys), maxOf(ys));
  const xt = niceTicks(px[0], px[1], 6), yt = niceTicks(py[0], py[1], 6);
  const x = lin(xt.lo, xt.hi, m.l, c.W-m.r), y = lin(yt.lo, yt.hi, c.H-m.b, m.t);
  yAxis(c, m, y, yt.ticks, vfmt(yv), VARS[yv].label);
  xt.ticks.forEach(t => { S("line", {x1:x(t), x2:x(t), y1:m.t, y2:c.H-m.b, stroke:GRID}, c.svg);
    T(c.svg, x(t), c.H-m.b+16, vfmt(xv)(t), {"text-anchor":"middle","font-size":11,fill:TXT}); });
  T(c.svg, (m.l+c.W-m.r)/2, c.H-6, VARS[xv].label, {"text-anchor":"middle","font-size":11,fill:TXT});
  xAxisLine(c, m);
  const cats = cb === "none" ? [] : groupBy(rows, cb).map(g => g.label);
  const colorOf = r => cb === "none" ? PALETTE[0] : PALETTE[cats.indexOf(DIMS[cb].get(r)) % PALETTE.length];
  let szMin = 0, szMax = 1;
  if (sb !== "none") { const sv = rows.map(r=>r[sb]); szMin = minOf(sv); szMax = maxOf(sv); }
  const radius = r => sb === "none" ? 5 : 3 + 15*Math.sqrt(szMax>szMin ? (r[sb]-szMin)/(szMax-szMin) : 0.5);
  if (trend && rows.length > 2) {
    const mx = mean(xs), my = mean(ys); let sxy = 0, sxx = 0;
    rows.forEach(r => { sxy += (r[xv]-mx)*(r[yv]-my); sxx += (r[xv]-mx)*(r[xv]-mx); });
    if (sxx > 0) {
      const b = sxy/sxx, a = my - b*mx, x0 = minOf(xs), x1 = maxOf(xs);
      S("line", {x1:x(x0), y1:y(a+b*x0), x2:x(x1), y2:y(a+b*x1), stroke:"#111827", "stroke-width":1.5, "stroke-dasharray":"6 4"}, c.svg);
    }
  }
  rows.forEach(r => {
    const dot = S("circle", {cx:x(r[xv]), cy:y(r[yv]), r:radius(r), fill:colorOf(r), "fill-opacity":sb==="none"?0.85:0.55, stroke:"#fff", "stroke-width":1}, c.svg);
    hover(dot, () => "<b>"+esc(r.id)+" - "+esc(r.vehicle)+"</b><br>"+esc(r.person)+" ("+esc(r.type)+")<br>"+VARS[xv].short+": "+vfull(xv)(r[xv])+
      "<br>"+VARS[yv].short+": "+vfull(yv)(r[yv]) + (sb!=="none" ? "<br>"+VARS[sb].short+": "+vfull(sb)(r[sb]) : ""));
  });
  const rr = corr(xs, ys);
  T(c.svg, c.W-m.r, 14, "r = " + (Number.isFinite(rr) ? rr.toFixed(2) : "n/a") + "   (n = " + rows.length + ")", {"text-anchor":"end","font-size":12,fill:"#111827"});
  if (cb !== "none") legend(c, cats.map((s,i) => ({label:s, color:PALETTE[i%PALETTE.length]})), m.l, 14);
}

function drawBox() {
  const v = val("box-var"), dim = val("box-dim"), F = vfmt(v);
  const groups = groupBy(ROWS, dim).map(g => {
    const vals = g.rows.map(r=>r[v]).filter(Number.isFinite).sort((a,b)=>a-b), n = vals.length;
    const q1 = quantile(vals,.25), md = quantile(vals,.5), q3 = quantile(vals,.75), iqr = q3-q1;
    const inside = vals.filter(x => x >= q1-1.5*iqr && x <= q3+1.5*iqr);
    return {key:g.key, label:g.label, n:n, q1:q1, md:md, q3:q3, mean:mean(vals), lo:inside[0], hi:inside[inside.length-1],
            out:vals.filter(x => x < q1-1.5*iqr || x > q3+1.5*iqr), min:vals[0], max:vals[n-1]};
  }).filter(g => g.n > 0);
  if (dim !== "month") groups.sort((a,b) => b.md - a.md);
  const c = canvas("box-chart", 380);
  if (!groups.length) return emptyMsg(c);
  const all = groups.map(g => [g.min, g.max]).reduce((a,b) => a.concat(b), []);
  const nt = niceTicks(minOf(all), maxOf(all)), rot = groups.length > 6, m = {l:64, r:16, t:16, b:rot?74:44};
  const y = lin(nt.lo, nt.hi, c.H-m.b, m.t);
  yAxis(c, m, y, nt.ticks, F, VARS[v].label);
  const bw = (c.W-m.l-m.r)/groups.length, boxW = Math.min(bw*0.55, 80);
  groups.forEach((g,i) => {
    const xc = m.l + bw*(i+0.5), col = PALETTE[i % PALETTE.length];
    S("line", {x1:xc, x2:xc, y1:y(g.lo), y2:y(g.hi), stroke:"#374151"}, c.svg);
    S("line", {x1:xc-boxW/4, x2:xc+boxW/4, y1:y(g.lo), y2:y(g.lo), stroke:"#374151"}, c.svg);
    S("line", {x1:xc-boxW/4, x2:xc+boxW/4, y1:y(g.hi), y2:y(g.hi), stroke:"#374151"}, c.svg);
    const box = S("rect", {x:xc-boxW/2, y:y(g.q3), width:boxW, height:Math.max(1,y(g.q1)-y(g.q3)), fill:col, "fill-opacity":0.75, stroke:"#374151"}, c.svg);
    S("line", {x1:xc-boxW/2, x2:xc+boxW/2, y1:y(g.md), y2:y(g.md), stroke:"#111827", "stroke-width":2.5}, c.svg);
    const dm = y(g.mean);
    S("path", {d:"M"+xc+","+(dm-5)+" L"+(xc+5)+","+dm+" L"+xc+","+(dm+5)+" L"+(xc-5)+","+dm+" Z", fill:"#fff", stroke:"#111827"}, c.svg);
    g.out.forEach(o => S("circle", {cx:xc, cy:y(o), r:3.5, fill:"none", stroke:"#374151"}, c.svg));
    hover(box, () => "<b>"+esc(g.label)+"</b> (n = "+g.n+")<br>Median: "+vfull(v)(g.md)+"<br>Mean: "+vfull(v)(g.mean)+
      "<br>Q1 / Q3: "+vfull(v)(g.q1)+" / "+vfull(v)(g.q3)+"<br>IQR: "+vfull(v)(g.q3-g.q1)+"<br>Min / Max: "+vfull(v)(g.min)+" / "+vfull(v)(g.max)+
      "<br>Outliers: "+g.out.length);
    clickable(box, dim, g.key);
    xLabel(c, xc, c.H-m.b+16, g.label, rot);
  });
  xAxisLine(c, m);
}

function heatColor(v) {
  if (!Number.isFinite(v)) return "#e5e7eb";
  const t = Math.abs(v), base = v >= 0 ? [220,38,38] : [37,99,235], mix = k => Math.round(255 + (k-255)*t);
  return "rgb("+mix(base[0])+","+mix(base[1])+","+mix(base[2])+")";
}
function drawHeat() {
  const keys = ["cost","list","disc","sale","profit","margin"], n = keys.length;
  const m = {l:92, t:10, b:92, r:16};
  const c0 = $("heat-chart"), W = Math.max(320, c0.clientWidth || 600), cell = Math.min((W-m.l-m.r)/n, 62), H = m.t + n*cell + m.b;
  const c = canvas("heat-chart", H);
  if (ROWS.length < 2) return emptyMsg(c);
  keys.forEach((kx,i) => {
    T(c.svg, m.l-8, m.t + cell*(i+0.5)+4, VARS[kx].short, {"text-anchor":"end","font-size":11.5,fill:"#374151"});
    const lx = m.l + cell*(i+0.5), ly = m.t + n*cell + 14;
    T(c.svg, lx, ly, VARS[kx].short, {"text-anchor":"end","font-size":11.5,fill:"#374151", transform:"rotate(-40 "+lx+" "+ly+")"});
    keys.forEach((ky,j) => {
      const r = corr(ROWS.map(q=>q[kx]), ROWS.map(q=>q[ky]));
      const rect = S("rect", {x:m.l+cell*j, y:m.t+cell*i, width:cell-1, height:cell-1, fill:heatColor(r)}, c.svg);
      T(c.svg, m.l+cell*(j+0.5), m.t+cell*(i+0.5)+4, Number.isFinite(r) ? r.toFixed(2) : "n/a",
        {"text-anchor":"middle","font-size":11.5,fill:Math.abs(r) > 0.6 ? "#fff" : "#111827","pointer-events":"none"});
      hover(rect, () => "<b>"+VARS[kx].short+" vs "+VARS[ky].short+"</b><br>r = "+(Number.isFinite(r) ? r.toFixed(3) : "n/a"));
    });
  });
}

/* ------------------------------------------------------------------ wiring */
const REDRAW = {bar:drawBar, line:drawLine, hist:drawHist, pie:drawPie, grp:()=>drawMulti("grp"), stk:()=>drawMulti("stk"),
                sc:drawScatter, box:drawBox, heat:drawHeat};
function safe(name, fn) {
  try { fn(); } catch (e) { console.error(name, e); }
}
function renderCharts() { Object.keys(REDRAW).forEach(k => safe(k, REDRAW[k])); }
function render() {
  ROWS = filtered();
  safe("kpis", renderKPIs); safe("stats", renderStats); safe("group", renderGroupTable);
  safe("freq", renderFreq); safe("table", renderTable); renderCharts();
}
function fillSelect(id, opts, def) {
  const s = $(id);
  s.innerHTML = opts.map(o => '<option value="'+o[0]+'">'+esc(o[1])+"</option>").join("");
  s.value = def;
}
function setupControls() {
  const dimOpts = Object.keys(DIMS).map(k => [k, DIMS[k].label]);
  const metOpts = Object.keys(METRICS).map(k => [k, METRICS[k].label]);
  const varOpts = VAR_KEYS.map(k => [k, VARS[k].label]);
  fillSelect("gs-var", varOpts, "sale");   fillSelect("gs-dim", dimOpts, "make");  fillSelect("fq-dim", dimOpts, "make");
  fillSelect("bar-dim", dimOpts, "make");  fillSelect("bar-met", metOpts, "sale");
  fillSelect("line-met", metOpts, "sale");
  fillSelect("hist-var", varOpts, "sale");
  fillSelect("pie-dim", dimOpts, "make");  fillSelect("pie-met", metOpts, "units");
  fillSelect("grp-dim", dimOpts, "person"); fillSelect("grp-split", dimOpts, "type"); fillSelect("grp-met", metOpts, "sale"); $("grp-mode").value = "grouped";
  fillSelect("stk-dim", dimOpts, "month");  fillSelect("stk-split", dimOpts, "type"); fillSelect("stk-met", metOpts, "sale"); $("stk-mode").value = "stacked";
  fillSelect("sc-x", varOpts, "list"); fillSelect("sc-y", varOpts, "profit");
  fillSelect("sc-color", [["none","None"]].concat(FILTER_DIMS.map(k => [k, DIMS[k].label])), "type");
  fillSelect("sc-size", [["none","None (scatter)"]].concat(varOpts), "none");
  fillSelect("box-var", varOpts, "sale"); fillSelect("box-dim", dimOpts, "make");
  document.querySelectorAll(".card[data-redraw]").forEach(card =>
    card.addEventListener("input", () => safe(card.dataset.redraw, REDRAW[card.dataset.redraw])));
  ["gs-var","gs-dim"].forEach(id => $(id).addEventListener("input", () => safe("group", renderGroupTable)));
  $("fq-dim").addEventListener("input", () => safe("freq", renderFreq));
}
function setupFilters() {
  FILTER_DIMS.forEach(d => {
    const box = $("f-" + d);
    [...new Set(DATA.map(DIMS[d].get))].sort().forEach(v => {
      const b = document.createElement("button");
      b.className = "chip"; b.type = "button"; b.textContent = v; b.dataset.v = v;
      b.addEventListener("click", () => { const s = state.sel[d]; if (s.has(v)) s.delete(v); else s.add(v); syncFilterUI(); render(); });
      box.appendChild(b);
    });
  });
  $("f-from").min = $("f-to").min = MIN_DATE; $("f-from").max = $("f-to").max = MAX_DATE;
  ["f-pmin","f-pmax"].forEach(id => { const e = $(id); e.min = MIN_SALE; e.max = MAX_SALE; e.step = 500; });
  $("f-from").addEventListener("input", e => { state.from = e.target.value || MIN_DATE; if (state.from > state.to) state.to = state.from; syncFilterUI(); render(); });
  $("f-to").addEventListener("input", e => { state.to = e.target.value || MAX_DATE; if (state.to < state.from) state.from = state.to; syncFilterUI(); render(); });
  $("f-pmin").addEventListener("input", e => { state.pmin = +e.target.value; if (state.pmin > state.pmax) state.pmax = state.pmin; syncFilterUI(); render(); });
  $("f-pmax").addEventListener("input", e => { state.pmax = +e.target.value; if (state.pmax < state.pmin) state.pmin = state.pmax; syncFilterUI(); render(); });
  const reset = () => { FILTER_DIMS.forEach(d => state.sel[d].clear()); state.from = MIN_DATE; state.to = MAX_DATE;
    state.pmin = MIN_SALE; state.pmax = MAX_SALE; syncFilterUI(); render(); };
  $("f-reset").addEventListener("click", reset); $("pill-reset").addEventListener("click", reset);
  $("f-csv").addEventListener("click", downloadCSV);
}
function syncFilterUI() {
  FILTER_DIMS.forEach(d => document.querySelectorAll("#f-"+d+" .chip").forEach(b => b.classList.toggle("on", state.sel[d].has(b.dataset.v))));
  $("f-from").value = state.from; $("f-to").value = state.to;
  $("f-pmin").value = state.pmin; $("f-pmax").value = state.pmax;
  $("f-price-out").textContent = fmtMoney(state.pmin) + " to " + fmtMoney(state.pmax);
}
function downloadCSV() {
  const q = s => '"' + String(s).replace(/"/g, '""') + '"';
  const lines = [TABLE_COLS.map(c => q(c[1])).join(",")].concat(ROWS.map(r => TABLE_COLS.map(c => typeof r[c[0]] === "number" ? r[c[0]] : q(r[c[0]])).join(",")));
  const a = document.createElement("a");
  a.href = URL.createObjectURL(new Blob([lines.join("\n")], {type:"text/csv"}));
  a.download = "filtered_sales.csv"; document.body.appendChild(a); a.click(); a.remove();
}
let resizeTimer = null;
window.addEventListener("resize", () => { clearTimeout(resizeTimer); resizeTimer = setTimeout(renderCharts, 150); });

setupControls(); setupFilters(); syncFilterUI(); render();
</script>
</body>
</html>
"""

# ----------------------------------------------------------------------------
# 3. SAVE THE PAGE AND OPEN IT
# ----------------------------------------------------------------------------
html = PAGE.replace("__DATA__", data_json).replace("__SOURCE__", excel_file.name)
output = folder / "sales_interactive_dashboard.html"
output.write_text(html, encoding="utf-8")
print(f"Dashboard saved to {output}  ({len(records)} sales)")
webbrowser.open(output.as_uri())
