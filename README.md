# Sales Performance & Revenue Analytics Dashboard

Mini project (Trionix Tech) - analysis of the Superstore sales dataset (Jan 2023 - Dec 2026) using Python and Excel. The analysis uses a 50-row random sample (random_state=1) of the full dataset.

## Headline results (50-row sample)
| KPI | Value |
|---|---|
| Total Sales | $9,266 |
| Total Profit | $1,385 (14.9% margin) |
| Orders / Customers | 50 / 49 |
| Average Order Value | $185 |

Key insights: Technology (22.0%) and Office Supplies (17.0%) are the profit drivers while Furniture earns 1.9%; discounts above 20% cause losses; South and West are the strongest regions; Q3 and Q4 give 65% of sales.

![Dashboard](charts/dashboard.png)

## Project structure
```
Sales_Dashboard.xlsx        Excel dashboard (Data, Analysis, Dashboard sheets; formula-driven, native charts)
analysis.py                 Python: cleaning, KPIs, charts, dashboard image
build_excel.py              Builds Sales_Dashboard.xlsx from the cleaned data
data/                       Original .xls, converted .xlsx, 50-row sample (orders_sample.csv), metrics.json
charts/                     Chart PNGs and dashboard screenshots
report/Sales_Analytics_Report.docx   Word report
```

## How to run
```bash
pip install -r requirements.txt
python analysis.py       # creates charts/ and data/orders_sample.csv
python build_excel.py    # creates Sales_Dashboard.xlsx
```

## Tools
Python (pandas, matplotlib, openpyxl), Microsoft Excel.
