-- =====================================================================
-- Superstore sales performance analysis (SQLite)
-- Table: orders
-- Run all:  python run_analysis.py  (loads superstore.csv, runs every query)
-- MySQL/PostgreSQL note: replace strftime('%Y-%m', order_date) with
--   DATE_FORMAT(order_date, '%Y-%m')  (MySQL) or TO_CHAR(order_date, 'YYYY-MM') (Postgres)
-- =====================================================================


-- name: 01_totals
-- Total sales, profit and overall profit margin
SELECT
    COUNT(DISTINCT order_id)                 AS orders,
    ROUND(SUM(sales), 2)                     AS total_sales,
    ROUND(SUM(profit), 2)                    AS total_profit,
    ROUND(100.0 * SUM(profit) / SUM(sales), 2) AS profit_margin_pct
FROM orders;


-- name: 02_sales_by_category
-- Sales and profit by category
SELECT
    category,
    ROUND(SUM(sales), 2)  AS sales,
    ROUND(SUM(profit), 2) AS profit,
    ROUND(100.0 * SUM(sales) / (SELECT SUM(sales) FROM orders), 1) AS share_of_sales_pct
FROM orders
GROUP BY category
ORDER BY sales DESC;


-- name: 03_sales_by_subcategory
-- Sales and profit by sub-category (worst profit first)
SELECT
    category,
    sub_category,
    ROUND(SUM(sales), 2)  AS sales,
    ROUND(SUM(profit), 2) AS profit,
    ROUND(100.0 * SUM(profit) / SUM(sales), 2) AS margin_pct
FROM orders
GROUP BY category, sub_category
ORDER BY profit ASC;


-- name: 04_margin_by_category
-- Profit margin by category
SELECT
    category,
    ROUND(100.0 * SUM(profit) / SUM(sales), 2) AS profit_margin_pct,
    ROUND(AVG(discount) * 100, 1)              AS avg_discount_pct
FROM orders
GROUP BY category
ORDER BY profit_margin_pct;


-- name: 05_top10_products
-- Top 10 products by sales
SELECT
    product_name,
    category,
    ROUND(SUM(sales), 2)  AS sales,
    ROUND(SUM(profit), 2) AS profit
FROM orders
GROUP BY product_name, category
ORDER BY sales DESC
LIMIT 10;


-- name: 06_sales_by_region
-- Sales, profit and margin by region
SELECT
    region,
    ROUND(SUM(sales), 2)  AS sales,
    ROUND(SUM(profit), 2) AS profit,
    ROUND(100.0 * SUM(profit) / SUM(sales), 2) AS margin_pct
FROM orders
GROUP BY region
ORDER BY sales DESC;


-- name: 07_mom_growth
-- Month-on-month sales growth using a CTE + LAG window function
WITH monthly AS (
    SELECT
        strftime('%Y-%m', order_date) AS month,
        SUM(sales)                    AS sales
    FROM orders
    GROUP BY month
)
SELECT
    month,
    ROUND(sales, 2)                                   AS sales,
    ROUND(LAG(sales) OVER (ORDER BY month), 2)        AS prev_month_sales,
    ROUND(100.0 * (sales - LAG(sales) OVER (ORDER BY month))
          / LAG(sales) OVER (ORDER BY month), 1)      AS mom_growth_pct
FROM monthly
ORDER BY month;


-- name: 08_yoy_growth
-- Year-on-year sales growth (same idea, by year)
WITH yearly AS (
    SELECT strftime('%Y', order_date) AS year, SUM(sales) AS sales, SUM(profit) AS profit
    FROM orders
    GROUP BY year
)
SELECT
    year,
    ROUND(sales, 2)  AS sales,
    ROUND(profit, 2) AS profit,
    ROUND(100.0 * (sales - LAG(sales) OVER (ORDER BY year))
          / LAG(sales) OVER (ORDER BY year), 1) AS yoy_growth_pct
FROM yearly
ORDER BY year;


-- name: 09_discount_bands
-- Loss-making order lines by discount band
SELECT
    CASE
        WHEN discount = 0     THEN '1. No discount'
        WHEN discount <= 0.10 THEN '2. 1-10%'
        WHEN discount <= 0.20 THEN '3. 11-20%'
        WHEN discount <= 0.30 THEN '4. 21-30%'
        WHEN discount <= 0.50 THEN '5. 31-50%'
        ELSE                       '6. Over 50%'
    END                                                    AS discount_band,
    COUNT(*)                                               AS order_lines,
    SUM(CASE WHEN profit < 0 THEN 1 ELSE 0 END)            AS loss_lines,
    ROUND(100.0 * SUM(CASE WHEN profit < 0 THEN 1 ELSE 0 END) / COUNT(*), 1) AS pct_loss_making,
    ROUND(SUM(sales), 2)                                   AS sales,
    ROUND(SUM(profit), 2)                                  AS profit,
    ROUND(100.0 * SUM(profit) / SUM(sales), 1)             AS margin_pct
FROM orders
GROUP BY discount_band
ORDER BY discount_band;


-- name: 10_discount_cutoff
-- Profit from lines discounted at 20% or less vs above 20%
SELECT
    CASE WHEN discount <= 0.20 THEN 'Discount <= 20%' ELSE 'Discount > 20%' END AS bucket,
    COUNT(*)                                    AS order_lines,
    ROUND(SUM(sales), 2)                        AS sales,
    ROUND(SUM(profit), 2)                       AS profit,
    ROUND(100.0 * SUM(profit) / SUM(sales), 1)  AS margin_pct
FROM orders
GROUP BY bucket;


-- name: 11_furniture_subcategories
-- Why Furniture margin is low: sub-category profit and average discount
SELECT
    sub_category,
    ROUND(SUM(sales), 2)                        AS sales,
    ROUND(SUM(profit), 2)                       AS profit,
    ROUND(100.0 * SUM(profit) / SUM(sales), 1)  AS margin_pct,
    ROUND(AVG(discount) * 100, 1)               AS avg_discount_pct
FROM orders
WHERE category = 'Furniture'
GROUP BY sub_category
ORDER BY profit;


-- name: 12_top_customers
-- Top 10 customers by sales, with their order count and profit
SELECT
    customer_name,
    segment,
    COUNT(DISTINCT order_id)  AS orders,
    ROUND(SUM(sales), 2)      AS sales,
    ROUND(SUM(profit), 2)     AS profit
FROM orders
GROUP BY customer_id, customer_name, segment
ORDER BY sales DESC
LIMIT 10;


-- name: 13_mom_selfjoin
-- Month-on-month growth again, with a self-join instead of LAG
WITH monthly AS (
    SELECT strftime('%Y-%m', order_date) AS month, SUM(sales) AS sales
    FROM orders
    GROUP BY month
)
SELECT
    cur.month,
    ROUND(cur.sales, 2)  AS sales,
    ROUND(prev.sales, 2) AS prev_month_sales,
    ROUND(100.0 * (cur.sales - prev.sales) / prev.sales, 1) AS mom_growth_pct
FROM monthly AS cur
LEFT JOIN monthly AS prev
       ON prev.month = strftime('%Y-%m', date(cur.month || '-01', '-1 month'))
ORDER BY cur.month;
