# Superstore Sales Performance Analysis

**SQL · Python (pandas, matplotlib) · Excel VBA · DAX**

An end-to-end analysis of 9,994 retail order lines to answer one business question:

> **Where does Superstore make and lose money, and what should it change?**

![Dashboard](images/dashboard.png)

---

## Key findings

### 1. Discounts above 20% destroy profit
| Discount | Share of order lines | Profit | Margin |
|---|---|---|---|
| 20% or less | 86% (8,601) | **+$421,773** | **+21.8%** |
| Above 20% | 14% (1,393) | **−$135,376** | **−37.3%** |

More than 91% of order lines in every band above 20% lose money, and **every** line above 50% does.

![Profit by discount band](images/03_profit_by_discount.png)

### 2. Furniture brings in a third of revenue but almost none of the profit
Furniture is **32.3% of sales ($742k)** but makes only **$18.5k profit, a 2.5% margin**, against 17.4% for Technology and 17.0% for Office Supplies.

| Furniture sub-category | Sales | Profit | Margin | Avg discount |
|---|---|---|---|---|
| Tables | $206,966 | **−$17,725** | −8.6% | 26.1% |
| Bookcases | $114,880 | **−$3,473** | −3.0% | 21.1% |
| Chairs | $328,449 | $26,590 | 8.1% | 17.0% |
| Furnishings | $91,705 | $13,059 | 14.2% | 13.8% |

The two loss-making sub-categories also have the highest discounts: finding 1 explains finding 2.

### 3. Sales are growing and peak at year end
Sales grew **+29.5% in 2017** and **+20.4% in 2018** (to $733k). September, November and December together bring in **43% of yearly sales**.

![Monthly sales](images/01_monthly_sales.png)

### Recommendations
1. **Cap discounts at 20%.** On 2015–2018 volumes, removing the losses on lines above 20% would have added up to $135k profit, about 47% more than the $286k earned.
2. **Reprice or rethink Tables and Bookcases**, which lose money at current discount levels.
3. **Plan stock and staff for Q4**, and look into **Central region**, which has the lowest margin (7.9%).

---

## Overall numbers
| Metric | Value |
|---|---|
| Order lines / orders | 9,994 / 5,009 |
| Period | Jan 2015 – Dec 2018 |
| Total sales | $2,297,201 |
| Total profit | $286,397 |
| Profit margin | 12.5% |
| Best region | West: $725k sales, 14.9% margin |

---

## Data
[Superstore dataset (Kaggle)](https://www.kaggle.com/datasets/vivek468/superstore-dataset-final): order lines from a US office-supplies retailer. It has 21 columns, including order and ship dates, customer, segment, region, state, category, sub-category, product, sales, quantity, discount and profit. File: [`data/superstore.csv`](data/superstore.csv).

## What's in this project

| Part | File | What it shows |
|---|---|---|
| **SQL analysis** | [`sql/analysis.sql`](sql/analysis.sql) | 13 queries: aggregations, `CASE` banding, CTEs, `LAG()` window function, self-join, `RANK`-style top-N |
| **Notebook** | [`analysis.ipynb`](analysis.ipynb) | Every query run with its output, plus charts and findings |
| **Query outputs** | [`results/`](results/) | Each query's result as a CSV |
| **Dashboard** | [`images/dashboard.png`](images/dashboard.png) | KPI cards, monthly trend, category, discount band vs profit, region |
| **Power BI measures** | [`powerbi/DAX_measures.dax`](powerbi/DAX_measures.dax) | Total Sales, Profit Margin %, YoY Growth % (`SAMEPERIODLASTYEAR`), date table, Discount Band column |
| **Excel VBA** | [`vba/FormatWeeklySummary.bas`](vba/FormatWeeklySummary.bas) | One-click formatting of the weekly summary sheet: bold header, number formats by column name, red negatives, autofit, frozen header, date stamp |
| **Excel output** | [`excel/`](excel/) | `weekly_summary.xlsx` (raw) and `weekly_summary_formatted.xlsx` (after formatting) |

### SQL highlights

**Month-on-month growth with a CTE and `LAG()`:**
```sql
WITH monthly AS (
    SELECT strftime('%Y-%m', order_date) AS month, SUM(sales) AS sales
    FROM orders
    GROUP BY month
)
SELECT month,
       ROUND(sales, 2) AS sales,
       ROUND(100.0 * (sales - LAG(sales) OVER (ORDER BY month))
             / LAG(sales) OVER (ORDER BY month), 1) AS mom_growth_pct
FROM monthly
ORDER BY month;
```

**Loss-making order lines by discount band:**
```sql
SELECT CASE WHEN discount = 0     THEN '1. No discount'
            WHEN discount <= 0.10 THEN '2. 1-10%'
            WHEN discount <= 0.20 THEN '3. 11-20%'
            WHEN discount <= 0.30 THEN '4. 21-30%'
            WHEN discount <= 0.50 THEN '5. 31-50%'
            ELSE                       '6. Over 50%' END AS discount_band,
       COUNT(*) AS order_lines,
       ROUND(100.0 * SUM(CASE WHEN profit < 0 THEN 1 ELSE 0 END) / COUNT(*), 1) AS pct_loss_making,
       ROUND(SUM(profit), 2) AS profit
FROM orders
GROUP BY discount_band
ORDER BY discount_band;
```

| Discount band | Order lines | % loss-making | Profit |
|---|---|---|---|
| No discount | 4,798 | 0.0% | $320,988 |
| 1–10% | 94 | 4.3% | $9,029 |
| 11–20% | 3,709 | 14.0% | $91,756 |
| 21–30% | 227 | 91.6% | −$10,369 |
| 31–50% | 310 | 91.6% | −$48,448 |
| Over 50% | 856 | 100.0% | −$76,559 |

---

## Run it yourself
```bash
pip install -r requirements.txt
python scripts/load_to_sqlite.py         # CSV -> superstore.db
python scripts/run_queries.py            # all 13 queries -> results/*.csv
python scripts/make_charts.py            # charts -> images/
python scripts/make_dashboard.py         # dashboard -> images/dashboard.png
python scripts/make_weekly_summary.py    # excel/weekly_summary.xlsx
python scripts/format_weekly_summary.py  # excel/weekly_summary_formatted.xlsx
```
Or open [`analysis.ipynb`](analysis.ipynb) in Jupyter and run all cells.

To use the VBA macro in Excel: open `excel/weekly_summary.xlsx`, press Alt+F11, choose File → Import File → `vba/FormatWeeklySummary.bas`, then press Alt+F8 and run **FormatWeeklySummary**.

## Project structure
```
├── analysis.ipynb          notebook with all queries, outputs and charts
├── data/superstore.csv     raw data (9,994 rows)
├── sql/analysis.sql        13 SQL queries
├── results/                query outputs (CSV)
├── images/                 dashboard and charts
├── scripts/                Python: load, query, charts, dashboard, Excel
├── powerbi/                DAX measures
├── vba/                    Excel VBA macro
└── excel/                  weekly summary, raw and formatted
```
