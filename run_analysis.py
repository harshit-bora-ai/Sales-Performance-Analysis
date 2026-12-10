"""run_analysis.py: the whole analysis in one script.

    pip install -r requirements.txt
    python run_analysis.py

1. Loads superstore.csv into a SQLite database (superstore.db)
2. Runs every query in analysis.sql and saves each result to results/<name>.csv
3. Draws dashboard.png, monthly_sales.png and profit_by_discount.png
4. Builds weekly_summary.xlsx and weekly_summary_formatted.xlsx
   (the Python version of the VBA macro in FormatWeeklySummary.bas)
"""

import re
import sqlite3
from datetime import datetime
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

HERE = Path(__file__).resolve().parent
DB = HERE / "superstore.db"
RESULTS = HERE / "results"
RESULTS.mkdir(exist_ok=True)

# --------------------------------------------------------------- 1. load
try:
    df = pd.read_csv(HERE / "superstore.csv", encoding="utf-8")
except UnicodeDecodeError:  # the Kaggle download is saved in latin-1
    df = pd.read_csv(HERE / "superstore.csv", encoding="latin-1")
df = df[df["Order Date"].notna()].copy()
df.columns = [c.strip().lower().replace(" ", "_").replace("-", "_") for c in df.columns]
for col in ["order_date", "ship_date"]:
    df[col] = pd.to_datetime(df[col], format="mixed").dt.strftime("%Y-%m-%d")

con = sqlite3.connect(DB)
df.to_sql("orders", con, if_exists="replace", index=False)
print(f"Loaded {len(df):,} rows into {DB.name}")

# --------------------------------------------------------------- 2. queries
sql_text = (HERE / "analysis.sql").read_text(encoding="utf-8")
blocks = re.split(r"^-- name: (\S+)\s*$", sql_text, flags=re.M)[1:]
R = {}
for name, query in zip(blocks[0::2], blocks[1::2]):
    R[name] = pd.read_sql_query(query, con)
    R[name].to_csv(RESULTS / f"{name}.csv", index=False)
    print(f"\n=== {name} ===")
    print(R[name].head(15).to_string(index=False))
print(f"\nSaved {len(R)} query results to results/")

# --------------------------------------------------------------- 3. charts
BLUE, ORANGE, INK, GREY, LINE = "#257de0", "#f47230", "#191919", "#666666", "#e5e5e5"
plt.rcParams.update({"font.size": 10, "axes.spines.top": False, "axes.spines.right": False,
                     "axes.edgecolor": "#cccccc", "xtick.color": GREY, "ytick.color": GREY,
                     "axes.titlesize": 11.5, "axes.titleweight": "bold",
                     "axes.titlelocation": "left", "axes.titlecolor": INK})
k = lambda x, _=None: f"${x/1000:,.0f}k"
mom, disc, reg, cat = R["07_mom_growth"], R["09_discount_bands"], R["06_sales_by_region"], R["02_sales_by_category"]
margin = R["04_margin_by_category"].set_index("category")["profit_margin_pct"]


def monthly_chart(ax):
    ax.plot(mom["month"], mom["sales"], color=BLUE, lw=2)
    ax.set_xticks(range(0, len(mom), 6), mom["month"][::6])
    ax.yaxis.set_major_formatter(k)
    ax.grid(axis="y", color=LINE)
    ax.set_title("Monthly sales")


def discount_chart(ax):
    ax.bar(disc["discount_band"].str[3:], disc["profit"],
           color=[BLUE if p >= 0 else ORANGE for p in disc["profit"]], width=0.6)
    ax.axhline(0, color="#999999", lw=1)
    ax.set_ylim(disc["profit"].min() * 1.45, disc["profit"].max() * 1.2)
    for x, (p, pct) in enumerate(zip(disc["profit"], disc["pct_loss_making"])):
        ax.text(x, p + (9000 if p >= 0 else -9000), f"{pct:.0f}% lines lose",
                ha="center", va="bottom" if p >= 0 else "top", fontsize=8.5, color=GREY)
    ax.yaxis.set_major_formatter(k)
    ax.set_title("Profit by discount band (orange = loss)")


def hbar(ax, labels, values, notes, title):
    ax.barh(labels, values, color=BLUE, height=0.55)
    for y, (v, n) in enumerate(zip(values, notes)):
        ax.text(v + 10000, y, f"{k(v)}  |  {n:.1f}% margin", va="center", color=INK)
    ax.set_xlim(0, values.max() * 1.5)
    ax.xaxis.set_major_formatter(k)
    ax.invert_yaxis()
    ax.set_title(title)


fig, ax = plt.subplots(figsize=(9, 3.6))
monthly_chart(ax)
fig.tight_layout(); fig.savefig(HERE / "monthly_sales.png", dpi=150); plt.close(fig)

fig, ax = plt.subplots(figsize=(8, 3.6))
discount_chart(ax)
fig.tight_layout(); fig.savefig(HERE / "profit_by_discount.png", dpi=150); plt.close(fig)

# dashboard
tot, yoy = R["01_totals"].iloc[0], R["08_yoy_growth"]
fig = plt.figure(figsize=(16, 9.6), facecolor="white")
gs = fig.add_gridspec(3, 4, height_ratios=[0.55, 1.6, 1.6], hspace=0.55, wspace=0.32,
                      left=0.05, right=0.98, top=0.9, bottom=0.07)
fig.text(0.05, 0.955, "Superstore Sales Performance, 2015-2018", fontsize=19, weight="bold", color=INK)
fig.text(0.05, 0.925, f"{len(df):,} order lines · {int(tot.orders):,} orders · US office-supplies retailer",
         fontsize=11, color=GREY)
kpis = [("Total Sales", f"${tot.total_sales/1e6:,.2f}M"),
        ("Total Profit", f"${tot.total_profit/1e3:,.0f}k"),
        ("Profit Margin", f"{tot.profit_margin_pct:.1f}%"),
        (f"YoY Sales Growth ({yoy.year.iloc[-1]})", f"{yoy.yoy_growth_pct.iloc[-1]:+.1f}%")]
for i, (label, value) in enumerate(kpis):
    ax = fig.add_subplot(gs[0, i]); ax.set_axis_off()
    ax.add_patch(plt.Rectangle((0, 0), 1, 1, transform=ax.transAxes, color="#f4f7fb", zorder=0))
    ax.text(0.06, 0.68, label, transform=ax.transAxes, color=GREY, fontsize=11)
    ax.text(0.06, 0.18, value, transform=ax.transAxes, color=INK, fontsize=24, weight="bold")
monthly_chart(fig.add_subplot(gs[1, :2]))
hbar(fig.add_subplot(gs[1, 2:]), cat["category"], cat["sales"], [margin[c] for c in cat["category"]],
     "Sales by category (label: sales | profit margin)")
discount_chart(fig.add_subplot(gs[2, :2]))
hbar(fig.add_subplot(gs[2, 2:]), reg["region"], reg["sales"], reg["margin_pct"],
     "Sales by region (label: sales | profit margin)")
fig.savefig(HERE / "dashboard.png", dpi=110); plt.close(fig)
print("Saved dashboard.png, monthly_sales.png, profit_by_discount.png")

# --------------------------------------------------------------- 4. Excel
weekly = pd.read_sql_query("""
    SELECT date(order_date, 'weekday 1', '-7 days') AS week_start,
           COUNT(DISTINCT order_id) AS orders, SUM(sales) AS sales, SUM(profit) AS profit
    FROM orders
    WHERE strftime('%Y', order_date) = (SELECT MAX(strftime('%Y', order_date)) FROM orders)
    GROUP BY week_start ORDER BY week_start""", con)
con.close()
weekly["week_start"] = pd.to_datetime(weekly["week_start"])
weekly["margin"] = weekly["profit"] / weekly["sales"]
weekly.columns = ["Week Start", "Orders", "Sales", "Profit", "Profit Margin"]
raw_path = HERE / "weekly_summary.xlsx"
weekly.to_excel(raw_path, sheet_name="Weekly Summary", index=False)

# Same formatting as the VBA macro
wb = load_workbook(raw_path)
ws = wb["Weekly Summary"]
thin = Side(style="thin", color="D9D9D9")
formats = {"week": "dd-mmm-yyyy", "margin": "0.0%;[Red]-0.0%",
           "profit": "$#,##0.00;[Red]-$#,##0.00", "sales": "$#,##0.00", "orders": "#,##0"}
for c in range(1, ws.max_column + 1):
    header = ws.cell(1, c)
    header.font = Font(bold=True, color="FFFFFF")
    header.fill = PatternFill("solid", fgColor="1F4E79")
    header.alignment = Alignment(horizontal="center")
    fmt = next(f for key, f in formats.items() if key in str(header.value).lower())
    for r in range(1, ws.max_row + 1):
        ws.cell(r, c).border = Border(left=thin, right=thin, top=thin, bottom=thin)
        if r > 1:
            ws.cell(r, c).number_format = fmt
    ws.column_dimensions[header.column_letter].width = 15
ws.auto_filter.ref = ws.dimensions
ws.freeze_panes = "A2"
ws["G1"], ws["H1"] = "Last formatted:", datetime.now()
ws["G1"].font = Font(bold=True)
ws["H1"].number_format = "dd-mmm-yyyy hh:mm"
ws.column_dimensions["G"].width, ws.column_dimensions["H"].width = 16, 18
wb.save(HERE / "weekly_summary_formatted.xlsx")
print("Saved weekly_summary.xlsx and weekly_summary_formatted.xlsx")
