"""
Sales Performance & Revenue Analytics - Superstore dataset
Run:  python analysis.py
Needs: pandas, matplotlib, openpyxl (and xlrd if reading the original .xls)
Outputs: charts/*.png, charts/dashboard.png, data/orders_sample.csv, data/metrics.json
"""
import json, os
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.ticker import FuncFormatter

BASE = os.path.dirname(os.path.abspath(__file__))
SRC = os.path.join(BASE, "data", "superstore_converted.xlsx")   # xls -> xlsx copy (same data)
os.makedirs(f"{BASE}/charts", exist_ok=True)

# ---------- 1. LOAD ----------
xl = pd.ExcelFile(SRC)
orders, returns, people = xl.parse("Orders"), xl.parse("Returns"), xl.parse("People")

# ---------- 2. CLEAN / PREPARE ----------
orders = orders.drop_duplicates()
# Mini project: work on a 50-row sample of the full dataset (reproducible with random_state=1)
FULL_ROWS = len(orders)
orders = orders.sample(50, random_state=1).sort_values("Order Date").reset_index(drop=True)
orders["Year"] = orders["Order Date"].dt.year
orders["Month"] = orders["Order Date"].dt.month
orders["Quarter"] = orders["Order Date"].dt.quarter
orders["YearQuarter"] = orders["Year"].astype(str) + "-Q" + orders["Quarter"].astype(str)
orders["Ship Days"] = (orders["Ship Date"] - orders["Order Date"]).dt.days
orders["Profit Margin"] = orders["Profit"] / orders["Sales"]
orders["Returned"] = orders["Order ID"].isin(returns["Order ID"])
orders["Discount Band"] = pd.cut(orders["Discount"], [-0.01, 0, 0.2, 0.3, 0.5, 1.0],
                                 labels=["0%", "1-20%", "21-30%", "31-50%", ">50%"])
orders.to_csv(f"{BASE}/data/orders_sample.csv", index=False)

# ---------- 3. KPIs ----------
sales, profit = orders.Sales.sum(), orders.Profit.sum()
kpi = dict(total_sales=sales, total_profit=profit, profit_margin=profit / sales,
           orders=int(orders["Order ID"].nunique()), customers=int(orders["Customer ID"].nunique()),
           units=int(orders.Quantity.sum()), avg_order_value=sales / orders["Order ID"].nunique(),
           avg_discount=orders.Discount.mean(), return_rate_orders=orders.groupby("Order ID").Returned.max().mean(),
           loss_making_lines=int((orders.Profit < 0).sum()), loss_total=orders.loc[orders.Profit < 0, "Profit"].sum())
yr = orders.groupby("Year").agg(Sales=("Sales", "sum"), Profit=("Profit", "sum"), Orders=("Order ID", "nunique"))
yr["Margin"] = yr.Profit / yr.Sales
yr["Sales Growth"] = yr.Sales.pct_change()

def agg(col):
    g = orders.groupby(col).agg(Sales=("Sales", "sum"), Profit=("Profit", "sum"), Qty=("Quantity", "sum"))
    g["Margin"] = g.Profit / g.Sales
    return g
cat, reg, seg, sub, state, ship = map(agg, ["Category", "Region", "Segment", "Sub-Category", "State/Province", "Ship Mode"])
disc = orders.groupby("Discount Band", observed=True).agg(Sales=("Sales", "sum"), Profit=("Profit", "sum"), Lines=("Sales", "size"))
disc["Margin"] = disc.Profit / disc.Sales
month = orders.groupby("YearQuarter").Sales.sum()
season = orders.groupby("Quarter").Sales.sum()
topcust = state.sort_values("Sales", ascending=False).head(5)

json.dump(dict(kpi=kpi, year=yr.reset_index().to_dict("records"), category=cat.reset_index().to_dict("records"),
               region=reg.reset_index().to_dict("records"), segment=seg.reset_index().to_dict("records"),
               discount=disc.reset_index().astype({"Discount Band": str}).to_dict("records")),
          open(f"{BASE}/data/metrics.json", "w"), indent=2, default=float)

# ---------- 4. CHARTS ----------
plt.rcParams.update({"font.family": "DejaVu Sans", "axes.spines.top": False, "axes.spines.right": False})
NAVY, TEAL, ORANGE, RED, GREY = "#1F3A5F", "#2A9D8F", "#F4A261", "#E63946", "#8D99AE"
k = FuncFormatter(lambda x, _: f"${x:,.0f}")

def save(fig, name): fig.tight_layout(); fig.savefig(f"{BASE}/charts/{name}.png", dpi=150); plt.close(fig)

def c_trend(ax):
    ax.plot(range(len(month)), month.values, color=NAVY, lw=2, marker="o"); ax.fill_between(range(len(month)), month.values, color=NAVY, alpha=.1)
    ax.set_xticks(range(len(month))); ax.set_xticklabels(month.index, rotation=60, fontsize=7)
    ax.set_title("Quarterly Sales Trend (2023-2026)", fontweight="bold", loc="left"); ax.yaxis.set_major_formatter(k)
def c_year(ax):
    x = range(len(yr)); ax.bar([i - .2 for i in x], yr.Sales, .4, color=NAVY, label="Sales"); ax.bar([i + .2 for i in x], yr.Profit, .4, color=TEAL, label="Profit")
    ax.set_xticks(list(x)); ax.set_xticklabels(yr.index); ax.yaxis.set_major_formatter(k); ax.legend(frameon=False)
    ax.set_title("Yearly Sales vs Profit", fontweight="bold", loc="left")
def c_cat(ax):
    d = cat.sort_values("Sales"); ax.barh(d.index, d.Sales, color=NAVY, label="Sales"); ax.barh(d.index, d.Profit, color=TEAL, label="Profit")
    ax.xaxis.set_major_formatter(k); ax.legend(frameon=False, loc="upper center", bbox_to_anchor=(.5,-.12), ncol=2, fontsize=8); ax.set_title("Sales & Profit by Category", fontweight="bold", loc="left")
    for i, (n, r) in enumerate(d.iterrows()): ax.text(r.Sales, i, f"  margin {r.Margin:.1%}", va="center", fontsize=8)
    ax.set_xlim(0, d.Sales.max() * 1.45)
def c_reg(ax):
    d = reg.sort_values("Sales"); ax.barh(d.index, d.Sales, color=NAVY); ax.xaxis.set_major_formatter(k)
    for i, (n, r) in enumerate(d.iterrows()): ax.text(r.Sales, i, f"  {r.Margin:.1%} margin", va="center", fontsize=8)
    ax.set_xlim(0, d.Sales.max() * 1.3); ax.set_title("Sales by Region (with profit margin)", fontweight="bold", loc="left")
def c_sub(ax):
    d = sub.sort_values("Profit"); ax.barh(d.index, d.Profit, color=[RED if v < 0 else TEAL for v in d.Profit])
    ax.xaxis.set_major_formatter(k); ax.set_title("Profit by Sub-Category", fontweight="bold", loc="left"); ax.tick_params(axis="y", labelsize=8)
def c_disc(ax):
    ax.bar(disc.index.astype(str), disc.Profit, color=[TEAL if v > 0 else RED for v in disc.Profit]); ax.yaxis.set_major_formatter(k)
    ax.axhline(0, color="black", lw=.8); ax.set_title("Profit by Discount Band", fontweight="bold", loc="left")
def c_state(ax):
    d = state.sort_values("Profit"); d = pd.concat([d.head(5), d.tail(5)]); d = d[~d.index.duplicated()]; ax.barh(d.index, d.Profit, color=[RED if v < 0 else TEAL for v in d.Profit])
    ax.xaxis.set_major_formatter(k); ax.set_title("Top 5 & Bottom 5 States by Profit (sample)", fontweight="bold", loc="left"); ax.tick_params(axis="y", labelsize=8)
def c_seg(ax):
    ax.pie(seg.Sales, labels=seg.index, autopct="%1.0f%%", colors=[NAVY, TEAL, ORANGE], wedgeprops=dict(width=.45), textprops=dict(fontsize=8))
    ax.set_title("Sales Share by Segment", fontweight="bold", loc="left")
def c_season(ax):
    ax.bar(season.index, season.values, color=[ORANGE if v == season.max() else NAVY for v in season.values]); ax.yaxis.set_major_formatter(k)
    ax.set_xticks(range(1, 5)); ax.set_xticklabels(["Q1", "Q2", "Q3", "Q4"]); ax.set_title("Sales by Quarter (all years)", fontweight="bold", loc="left")
def c_cust(ax):
    d = topcust.sort_values("Sales"); ax.barh(d.index, d.Sales, color=NAVY); ax.xaxis.set_major_formatter(k)
    ax.set_title("Top 5 States by Sales", fontweight="bold", loc="left"); ax.tick_params(axis="y", labelsize=8)

charts = dict(monthly_trend=c_trend, yearly=c_year, category=c_cat, region=c_reg, subcategory=c_sub,
              discount=c_disc, state=c_state, segment=c_seg, seasonality=c_season, customers=c_cust)
for n, f in charts.items():
    fig, ax = plt.subplots(figsize=(7, 4)); f(ax); save(fig, n)

# ---------- 5. DASHBOARD IMAGE ----------
fig = plt.figure(figsize=(20, 12.5), facecolor="#F4F6F9")
fig.text(.02, .965, "Sales Performance & Revenue Analytics Dashboard", fontsize=24, fontweight="bold", color=NAVY)
fig.text(.02, .935, "Superstore dataset (50-row sample) | Orders 2023 - 2026 | United States", fontsize=11, color=GREY)
cards = [("Total Sales", f"${sales:,.0f}"), ("Total Profit", f"${profit:,.0f}"), ("Profit Margin", f"{profit/sales:.1%}"),
         ("Orders", f"{kpi['orders']:,}"), ("Customers", f"{kpi['customers']:,}"), ("Avg Order Value", f"${kpi['avg_order_value']:,.0f}")]
for i, (t, v) in enumerate(cards):
    ax = fig.add_axes([.02 + i * .1633, .835, .155, .085]); ax.set_facecolor("white"); ax.set_xticks([]); ax.set_yticks([])
    for s in ax.spines.values(): s.set_color("#DDE2EA")
    ax.text(.5, .66, v, ha="center", fontsize=22, fontweight="bold", color=NAVY, transform=ax.transAxes)
    ax.text(.5, .18, t, ha="center", fontsize=11, color=GREY, transform=ax.transAxes)
grid = [(c_trend, [.05, .56, .43, .24]), (c_year, [.54, .56, .20, .24]), (c_seg, [.78, .56, .20, .24]),
        (c_cat, [.08, .30, .20, .20]), (c_reg, [.33, .30, .20, .20]), (c_disc, [.60, .30, .18, .20]), (c_season, [.82, .30, .16, .20]),
        (c_sub, [.09, .04, .22, .20]), (c_state, [.45, .04, .22, .20]), (c_cust, [.80, .04, .18, .20])]
for f, pos in grid:
    ax = fig.add_axes(pos); ax.set_facecolor("white"); f(ax)
fig.savefig(f"{BASE}/charts/dashboard.png", dpi=110, facecolor=fig.get_facecolor()); plt.close(fig)
print("Done. KPIs:", {a: round(b, 3) for a, b in kpi.items()})
