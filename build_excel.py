"""Builds Sales_Dashboard.xlsx (Data + Analysis formulas + Dashboard with native charts)."""
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.utils import get_column_letter as L

df = pd.read_csv("data/orders_sample.csv", parse_dates=["Order Date", "Ship Date"])
df["YearQuarter"] = df["Year"].astype(str) + "-Q" + df["Order Date"].dt.quarter.astype(str)
df["First Line Of Order"] = (~df.duplicated("Order ID")).astype(int)
df["First Order Of Customer"] = (~df.duplicated("Customer ID")).astype(int)
cols = ["Row ID","Order ID","Order Date","Ship Date","Ship Mode","Customer ID","Customer Name","Segment","Country/Region",
        "City","State/Province","Postal Code","Region","Product ID","Category","Sub-Category","Product Name","Sales","Quantity",
        "Discount","Profit","Year","YearQuarter","First Line Of Order","First Order Of Customer"]
df = df[cols]; N = len(df) + 1
F = "Arial"; NAVY = "1F3A5F"; TEAL = "2A9D8F"
hfont = Font(name=F, bold=True, color="FFFFFF"); hfill = PatternFill("solid", fgColor=NAVY)
thin = Side(style="thin", color="DDE2EA"); box = Border(left=thin, right=thin, top=thin, bottom=thin)

wb = Workbook()
dash = wb.active; dash.title = "Dashboard"
an = wb.create_sheet("Analysis"); data = wb.create_sheet("Data")

# ---------- Data ----------
data.append(cols)
for r in df.itertuples(index=False): data.append([x.to_pydatetime() if hasattr(x, "to_pydatetime") else x for x in r])
for c in data[1]: c.font = hfont; c.fill = hfill
for col in "CD":
    for c in data[col][1:]: c.number_format = "yyyy-mm-dd"
data.freeze_panes = "A2"; data.auto_filter.ref = f"A1:{L(len(cols))}{N}"
for i, w in enumerate([8,16,12,12,14,12,20,12,14,16,16,10,10,16,16,14,40,10,9,10,10,7,10,10,10], 1): data.column_dimensions[L(i)].width = w
for row in data.iter_rows(min_row=2, min_col=1, max_col=len(cols)):
    for c in row: c.font = Font(name=F, size=10)
rng = lambda col: f"Data!${col}$2:${col}${N}"
SALES, PROFIT, QTY, DISC = rng("R"), rng("U"), rng("S"), rng("T")

# ---------- Analysis ----------
an["A1"] = "Analysis tables (all values are live formulas on the Data sheet)"; an["A1"].font = Font(name=F, bold=True, size=14, color=NAVY)
def table(top, title, key_col, keys, extra_cond=None):
    an.cell(top, 1, title).font = Font(name=F, bold=True, size=12, color=TEAL)
    heads = [title.split(" by ")[-1], "Sales", "Profit", "Quantity", "Profit Margin", "Sales Share"]
    for j, h in enumerate(heads, 1):
        c = an.cell(top + 1, j, h); c.font = hfont; c.fill = hfill; c.alignment = Alignment(horizontal="center")
    first = top + 2; last = first + len(keys) - 1
    for i, k in enumerate(keys):
        r = first + i
        an.cell(r, 1, k)
        an.cell(r, 2, f"=SUMIFS({SALES},{rng(key_col)},$A{r})")
        an.cell(r, 3, f"=SUMIFS({PROFIT},{rng(key_col)},$A{r})")
        an.cell(r, 4, f"=SUMIFS({QTY},{rng(key_col)},$A{r})")
        an.cell(r, 5, f"=IFERROR(C{r}/B{r},0)")
        an.cell(r, 6, f"=B{r}/SUM($B${first}:$B${last})")
    for r in range(first, last + 1):
        for j in range(1, 7):
            c = an.cell(r, j); c.font = Font(name=F, size=10); c.border = box
        for j in (2, 3): an.cell(r, j).number_format = '$#,##0;[Red]-$#,##0'
        an.cell(r, 4).number_format = "#,##0"; an.cell(r, 5).number_format = "0.0%"; an.cell(r, 6).number_format = "0.0%"
    return first, last

years = sorted(df.Year.unique().tolist())
cats = sorted(df.Category.unique()); regs = sorted(df.Region.unique()); segs = sorted(df.Segment.unique())
ships = sorted(df["Ship Mode"].unique())
subs = df.groupby("Sub-Category").Profit.sum().sort_values(ascending=False).index.tolist()
t_year = table(3, "Yearly Performance by Year", "V", years)
t_cat = table(t_year[1] + 3, "Category Performance by Category", "O", cats)
t_reg = table(t_cat[1] + 3, "Regional Performance by Region", "M", regs)
t_seg = table(t_reg[1] + 3, "Segment Performance by Segment", "H", segs)
t_ship = table(t_seg[1] + 3, "Shipping Performance by Ship Mode", "E", ships)
t_sub = table(t_ship[1] + 3, "Sub-Category Performance by Sub-Category", "P", subs)

# Discount bands
top = t_sub[1] + 3
an.cell(top, 1, "Discount Impact by Discount Band").font = Font(name=F, bold=True, size=12, color=TEAL)
for j, h in enumerate(["Discount Band", "From (>)", "To (<=)", "Sales", "Profit", "Profit Margin", "Line Items"], 1):
    c = an.cell(top + 1, j, h); c.font = hfont; c.fill = hfill; c.alignment = Alignment(horizontal="center")
bands = [("0% (no discount)", -1, 0), ("1-20%", 0, 0.2), ("21-30%", 0.2, 0.3), ("31-50%", 0.3, 0.5), (">50%", 0.5, 1)]
d_first = top + 2
for i, (n, lo, hi) in enumerate(bands):
    r = d_first + i
    an.cell(r, 1, n); an.cell(r, 2, lo); an.cell(r, 3, hi)
    cond = f'{DISC},">"&$B{r},{DISC},"<="&$C{r}'
    an.cell(r, 4, f"=SUMIFS({SALES},{cond})"); an.cell(r, 5, f"=SUMIFS({PROFIT},{cond})")
    an.cell(r, 6, f"=IFERROR(E{r}/D{r},0)"); an.cell(r, 7, f"=COUNTIFS({cond})")
    for j in range(1, 8): an.cell(r, j).font = Font(name=F, size=10); an.cell(r, j).border = box
    an.cell(r, 2).font = Font(name=F, size=10, color="0000FF"); an.cell(r, 3).font = Font(name=F, size=10, color="0000FF")
    for j in (4, 5): an.cell(r, j).number_format = '$#,##0;[Red]-$#,##0'
    an.cell(r, 6).number_format = "0.0%"; an.cell(r, 7).number_format = "#,##0"
d_last = d_first + len(bands) - 1
an.cell(d_last + 1, 1, "Blue = editable band limits (assumption: bands chosen to separate low, medium and heavy discounting).").font = Font(name=F, italic=True, size=9)

# Monthly trend
top = d_last + 4
an.cell(top, 1, "Quarterly Sales Trend by Quarter").font = Font(name=F, bold=True, size=12, color=TEAL)
for j, h in enumerate(["Quarter", "Sales", "Profit"], 1):
    c = an.cell(top + 1, j, h); c.font = hfont; c.fill = hfill
months = sorted(df.YearQuarter.unique()); m_first = top + 2
for i, m in enumerate(months):
    r = m_first + i; an.cell(r, 1, m)
    an.cell(r, 2, f"=SUMIFS({SALES},{rng('W')},$A{r})"); an.cell(r, 3, f"=SUMIFS({PROFIT},{rng('W')},$A{r})")
    for j in (2, 3): an.cell(r, j).number_format = '$#,##0;[Red]-$#,##0'
    for j in (1, 2, 3): an.cell(r, j).font = Font(name=F, size=10); an.cell(r, j).border = box
m_last = m_first + len(months) - 1
for col, w in zip("ABCDEFG", [28, 14, 14, 14, 14, 14, 12]): an.column_dimensions[col].width = w

# ---------- Dashboard ----------
dash.sheet_view.showGridLines = False
dash.merge_cells("A1:T1"); dash["A1"] = "Sales Performance & Revenue Analytics Dashboard"
dash["A1"].font = Font(name=F, bold=True, size=22, color="FFFFFF"); dash["A1"].fill = hfill; dash["A1"].alignment = Alignment(vertical="center", indent=1)
dash.row_dimensions[1].height = 40
dash.merge_cells("A2:T2"); dash["A2"] = "Superstore dataset | 50-row sample, 2023 - 2026 | Figures are formulas linked to the Data and Analysis sheets"
dash["A2"].font = Font(name=F, italic=True, size=10, color="5A6B85")
kpis = [("TOTAL SALES", f"=SUM({SALES})", '$#,##0'), ("TOTAL PROFIT", f"=SUM({PROFIT})", '$#,##0'),
        ("PROFIT MARGIN", "=C5/A5", "0.0%"), ("ORDERS", f"=SUM({rng('X')})", "#,##0"),
        ("CUSTOMERS", f"=SUM({rng('Y')})", "#,##0"), ("AVG ORDER VALUE", "=A5/G5", "$#,##0")]
starts = [1, 4, 7, 10, 13, 16]
# KPI values live in row 5 at starts; labels row 4. (Margin uses C5? -> set explicitly below)
vals = {}
for (lab, f, nf), s in zip(kpis, starts):
    dash.merge_cells(start_row=4, start_column=s, end_row=4, end_column=s + 2)
    dash.merge_cells(start_row=5, start_column=s, end_row=5, end_column=s + 2)
    vals[lab] = f"{L(s)}5"
    dash.cell(4, s, lab).font = Font(name=F, bold=True, size=9, color="5A6B85")
    c = dash.cell(5, s, f); c.number_format = nf; c.font = Font(name=F, bold=True, size=20, color=NAVY)
    for rr in (4, 5):
        for cc in range(s, s + 3):
            dash.cell(rr, cc).fill = PatternFill("solid", fgColor="EEF2F7"); dash.cell(rr, cc).alignment = Alignment(horizontal="center", vertical="center")
dash.row_dimensions[5].height = 36
dash[vals["PROFIT MARGIN"]] = f"={vals['TOTAL PROFIT']}/{vals['TOTAL SALES']}"
dash[vals["AVG ORDER VALUE"]] = f"={vals['TOTAL SALES']}/{vals['ORDERS']}"
for lab, nf in (("PROFIT MARGIN", "0.0%"), ("AVG ORDER VALUE", "$#,##0")):
    dash[vals[lab]].number_format = nf; dash[vals[lab]].font = Font(name=F, bold=True, size=20, color=NAVY)
for i in range(1, 21): dash.column_dimensions[L(i)].width = 9.5

def ref(r1, r2, col): return Reference(an, min_col=col, min_row=r1, max_row=r2)
def style(ch, title, w=15.5, h=7.5):
    ch.title = title; ch.width = w; ch.height = h; ch.legend.position = "b" if ch.legend else None
# Monthly line
lc = LineChart(); lc.add_data(Reference(an, min_col=2, min_row=m_first - 1, max_row=m_last), titles_from_data=True)
lc.set_categories(ref(m_first, m_last, 1)); style(lc, "Quarterly Sales Trend", 19.8, 7.5); lc.legend = None; lc.y_axis.number_format = '$#,##0'
lc.x_axis.tickLblSkip = 1; lc.series[0].smooth = False; lc.series[0].graphicalProperties.line.solidFill = NAVY; lc.y_axis.delete = False; lc.x_axis.delete = False
dash.add_chart(lc, "A7")
# Yearly clustered
bc = BarChart(); bc.type = "col"; bc.add_data(Reference(an, min_col=2, max_col=3, min_row=t_year[0] - 1, max_row=t_year[1]), titles_from_data=True)
bc.set_categories(ref(t_year[0], t_year[1], 1)); style(bc, "Yearly Sales vs Profit", 16.5, 7.5); bc.y_axis.number_format = '$#,##0'
bc.y_axis.delete = False; bc.x_axis.delete = False; bc.series[0].graphicalProperties.solidFill = NAVY; bc.series[1].graphicalProperties.solidFill = TEAL; dash.add_chart(bc, "L7")
# Category
cc_ = BarChart(); cc_.type = "bar"; cc_.add_data(Reference(an, min_col=2, max_col=3, min_row=t_cat[0] - 1, max_row=t_cat[1]), titles_from_data=True)
cc_.set_categories(ref(t_cat[0], t_cat[1], 1)); style(cc_, "Sales & Profit by Category", 12.8, 7.5); cc_.y_axis.delete = False; cc_.x_axis.delete = False
cc_.y_axis.number_format = '$#,##0'; cc_.series[0].graphicalProperties.solidFill = NAVY; cc_.series[1].graphicalProperties.solidFill = TEAL; dash.add_chart(cc_, "A23")
# Region
rc = BarChart(); rc.type = "col"; rc.add_data(Reference(an, min_col=2, max_col=3, min_row=t_reg[0] - 1, max_row=t_reg[1]), titles_from_data=True)
rc.set_categories(ref(t_reg[0], t_reg[1], 1)); style(rc, "Sales & Profit by Region", 12.8, 7.5); rc.y_axis.delete = False; rc.x_axis.delete = False
rc.y_axis.number_format = '$#,##0'; rc.series[0].graphicalProperties.solidFill = NAVY; rc.series[1].graphicalProperties.solidFill = TEAL; dash.add_chart(rc, "H23")
# Segment pie
pc = PieChart(); pc.add_data(Reference(an, min_col=2, min_row=t_seg[0] - 1, max_row=t_seg[1]), titles_from_data=True)
pc.set_categories(ref(t_seg[0], t_seg[1], 1)); style(pc, "Sales Share by Segment", 10.8, 7.5)
pc.dataLabels = DataLabelList(); pc.dataLabels.showPercent = True; pc.dataLabels.showVal = False
pc.dataLabels.showCatName = False; pc.dataLabels.showSerName = False; pc.dataLabels.showLeaderLines = False
dash.add_chart(pc, "O23")
# Sub-category profit
sc = BarChart(); sc.type = "bar"; sc.add_data(Reference(an, min_col=3, min_row=t_sub[0] - 1, max_row=t_sub[1]), titles_from_data=True)
sc.set_categories(ref(t_sub[0], t_sub[1], 1)); style(sc, "Profit by Sub-Category", 19.8, 10); sc.legend = None
sc.x_axis.scaling.orientation = "maxMin"; sc.y_axis.delete = False; sc.x_axis.delete = False; sc.y_axis.number_format = '$#,##0'
sc.series[0].graphicalProperties.solidFill = TEAL; sc.series[0].invertIfNegative = False; sc.x_axis.tickLblPos = "low"; dash.add_chart(sc, "A39")
# Discount
dc = BarChart(); dc.type = "col"; dc.add_data(Reference(an, min_col=5, min_row=d_first - 1, max_row=d_last), titles_from_data=True)
dc.set_categories(ref(d_first, d_last, 1)); style(dc, "Profit by Discount Band", 16.5, 10); dc.legend = None
dc.y_axis.delete = False; dc.x_axis.delete = False; dc.y_axis.number_format = '$#,##0'; dc.series[0].graphicalProperties.solidFill = TEAL; dc.series[0].invertIfNegative = False; dc.x_axis.tickLblPos = "low"; dash.add_chart(dc, "L39")

# Key insights block
dash["A59"] = "KEY INSIGHTS"; dash["A59"].font = Font(name=F, bold=True, size=12, color=TEAL)
ins = ["Technology (22.0% margin) and Office Supplies (17.0%) are the profit drivers; Furniture earns only 1.9% despite $2,656 of sales.",
       "Binders, Tables, Bookcases and Supplies lose money; the 7 line items discounted above 20% lost $437 in total.",
       "South (25.2% margin) and West (18.9%) are the most profitable regions; Central (0.2%) and East (1.2%) barely break even.",
       "Q3 and Q4 contribute 65% of sales, so inventory and campaigns should be planned ahead of the second half of the year.",
       "Profit margin fell from 20.8% in 2023 to 5.3% in 2026; Pennsylvania is the weakest state (-$223 profit)."]
for i, t in enumerate(ins):
    dash.merge_cells(start_row=60 + i, start_column=1, end_row=60 + i, end_column=20)
    c = dash.cell(60 + i, 1, f"{i+1}. {t}"); c.font = Font(name=F, size=10); c.alignment = Alignment(wrap_text=True, vertical="top")
    dash.row_dimensions[60 + i].height = 18
wb.save("Sales_Dashboard.xlsx")
print("saved", N)

# render copy (only Dashboard visible) used to take the screenshot for the report
data.sheet_state = "hidden"; an.sheet_state = "hidden"
dash.page_setup.orientation = "portrait"; dash.page_setup.fitToWidth = 1; dash.page_setup.fitToHeight = 1
dash.sheet_properties.pageSetUpPr.fitToPage = True
wb.save("/home/claude/x/render.xlsx")
