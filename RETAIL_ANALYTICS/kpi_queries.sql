-- ============================================================
-- RETAIL ANALYTICS — SQL KPI Queries
-- Generic Edition (no brand-specific references)
-- Compatible with: SQLite, PostgreSQL, MySQL, BigQuery
--
-- Tables:
--   sales_data      → data/sales_data.csv
--   inventory_data  → data/inventory_data.csv
--   category_kpi    → data/category_kpi.csv
--   monthly_trend   → data/monthly_trend.csv
--   channel_kpi     → data/channel_kpi.csv
--
-- To load into SQLite:
--   python setup_db.py
-- ============================================================


-- ─────────────────────────────────────────────────────────────
-- Q1. TOTAL REVENUE, UNITS & GROSS PROFIT BY CATEGORY (FY 2024)
-- ─────────────────────────────────────────────────────────────
SELECT
    Category,
    COUNT(DISTINCT SKU_ID)                              AS Num_SKUs,
    SUM(Units_Sold)                                     AS Total_Units,
    ROUND(SUM(Revenue), 0)                              AS Total_Revenue,
    ROUND(SUM(Gross_Profit), 0)                         AS Total_Gross_Profit,
    ROUND(SUM(Gross_Profit) * 100.0 / SUM(Revenue), 1) AS Gross_Margin_Pct,
    ROUND(SUM(Revenue) / COUNT(DISTINCT SKU_ID), 0)    AS Revenue_Per_SKU
FROM sales_data
GROUP BY Category
ORDER BY Total_Revenue DESC;


-- ─────────────────────────────────────────────────────────────
-- Q2. REVENUE & MARGIN BY SALES CHANNEL  ← new dimension
-- ─────────────────────────────────────────────────────────────
SELECT
    Sales_Channel,
    COUNT(*)                                            AS Total_Orders,
    SUM(Units_Sold)                                     AS Total_Units,
    ROUND(SUM(Revenue), 0)                              AS Total_Revenue,
    ROUND(SUM(Gross_Profit), 0)                         AS Total_Gross_Profit,
    ROUND(SUM(Gross_Profit) * 100.0 / SUM(Revenue), 1) AS Gross_Margin_Pct,
    ROUND(AVG(Discount_Pct) * 100, 1)                  AS Avg_Discount_Pct
FROM sales_data
GROUP BY Sales_Channel
ORDER BY Total_Revenue DESC;


-- ─────────────────────────────────────────────────────────────
-- Q3. CHANNEL × CATEGORY CROSS-TAB
-- ─────────────────────────────────────────────────────────────
SELECT
    Sales_Channel,
    Category,
    ROUND(SUM(Revenue), 0)                              AS Revenue,
    SUM(Units_Sold)                                     AS Units,
    ROUND(SUM(Gross_Profit) * 100.0 / SUM(Revenue), 1) AS Margin_Pct
FROM sales_data
GROUP BY Sales_Channel, Category
ORDER BY Sales_Channel, Revenue DESC;


-- ─────────────────────────────────────────────────────────────
-- Q4. MONTHLY REVENUE TREND WITH MoM GROWTH (Window Function)
-- ─────────────────────────────────────────────────────────────
WITH monthly AS (
    SELECT
        Month,
        SUM(Revenue)       AS Total_Revenue,
        SUM(Units_Sold)    AS Total_Units,
        SUM(Gross_Profit)  AS Total_Gross_Profit,
        COUNT(*)           AS Total_Orders
    FROM sales_data
    GROUP BY Month
)
SELECT
    Month,
    ROUND(Total_Revenue, 0)         AS Total_Revenue,
    Total_Units,
    Total_Orders,
    ROUND(Total_Gross_Profit, 0)    AS Total_Gross_Profit,
    ROUND(
        (Total_Revenue - LAG(Total_Revenue) OVER (ORDER BY Month)) * 100.0
        / NULLIF(LAG(Total_Revenue) OVER (ORDER BY Month), 0), 1
    )                               AS MoM_Growth_Pct,
    ROUND(Total_Gross_Profit * 100.0 / Total_Revenue, 1) AS Gross_Margin_Pct
FROM monthly
ORDER BY Month;


-- ─────────────────────────────────────────────────────────────
-- Q5. TOP 10 SKUs BY REVENUE
-- ─────────────────────────────────────────────────────────────
SELECT
    SKU_ID,
    Product_Name,
    Category,
    SUM(Units_Sold)                   AS Total_Units,
    ROUND(SUM(Revenue), 0)            AS Total_Revenue,
    ROUND(SUM(Gross_Profit), 0)       AS Total_Gross_Profit,
    ROUND(AVG(Discount_Pct) * 100, 1) AS Avg_Discount_Pct
FROM sales_data
GROUP BY SKU_ID, Product_Name, Category
ORDER BY Total_Revenue DESC
LIMIT 10;


-- ─────────────────────────────────────────────────────────────
-- Q6. INVENTORY HEALTH: SELL-THROUGH & RISK CLASSIFICATION
-- ─────────────────────────────────────────────────────────────
SELECT
    Category,
    SKU_ID,
    Product_Name,
    Sell_Through_Rate_Pct,
    Weeks_of_Stock,
    Closing_Stock,
    Reorder_Point,
    Reorder_Flag,
    ROUND(Inventory_Value, 0) AS Inventory_Value,
    CASE
        WHEN Sell_Through_Rate_Pct >= 80 THEN 'High Performer'
        WHEN Sell_Through_Rate_Pct >= 50 THEN 'Moderate Performer'
        ELSE                                  'Slow Mover'
    END AS Performance_Tag,
    CASE
        WHEN Weeks_of_Stock < 2  THEN 'CRITICAL – Restock Now'
        WHEN Weeks_of_Stock < 4  THEN 'LOW – Plan Reorder'
        WHEN Weeks_of_Stock > 16 THEN 'OVERSTOCK – Discount Risk'
        ELSE                          'Healthy'
    END AS Inventory_Status
FROM inventory_data
ORDER BY Sell_Through_Rate_Pct DESC;


-- ─────────────────────────────────────────────────────────────
-- Q7. QUARTERLY PERFORMANCE BY CATEGORY (Q-on-Q)
-- ─────────────────────────────────────────────────────────────
SELECT
    CASE
        WHEN Month IN ('Jan-2024','Feb-2024','Mar-2024') THEN 'Q1'
        WHEN Month IN ('Apr-2024','May-2024','Jun-2024') THEN 'Q2'
        WHEN Month IN ('Jul-2024','Aug-2024','Sep-2024') THEN 'Q3'
        ELSE                                                  'Q4'
    END                                                 AS Quarter,
    Category,
    Sales_Channel,
    ROUND(SUM(Revenue), 0)                              AS Revenue,
    SUM(Units_Sold)                                     AS Units_Sold,
    ROUND(SUM(Gross_Profit) * 100.0 / SUM(Revenue), 1) AS Gross_Margin_Pct
FROM sales_data
GROUP BY Quarter, Category, Sales_Channel
ORDER BY Quarter, Revenue DESC;


-- ─────────────────────────────────────────────────────────────
-- Q8. DISCOUNT IMPACT BY CHANNEL (Margin Erosion Analysis)
-- ─────────────────────────────────────────────────────────────
SELECT
    Sales_Channel,
    CASE
        WHEN Discount_Pct = 0    THEN 'No Discount'
        WHEN Discount_Pct = 0.05 THEN '5% Off'
        WHEN Discount_Pct = 0.10 THEN '10% Off'
        ELSE                          '15%+ Off'
    END                                                  AS Discount_Band,
    COUNT(*)                                             AS Num_Orders,
    SUM(Units_Sold)                                      AS Total_Units,
    ROUND(SUM(Revenue), 0)                               AS Total_Revenue,
    ROUND(AVG(Gross_Profit * 100.0 / NULLIF(Revenue,0)),1) AS Avg_Margin_Pct
FROM sales_data
GROUP BY Sales_Channel, Discount_Band
ORDER BY Sales_Channel, Total_Revenue DESC;


-- ─────────────────────────────────────────────────────────────
-- Q9. REORDER PRIORITY LIST (Actionable Procurement View)
-- ─────────────────────────────────────────────────────────────
SELECT
    Category,
    SKU_ID,
    Product_Name,
    Closing_Stock,
    Reorder_Point,
    (Reorder_Point - Closing_Stock) AS Units_to_Reorder,
    Weeks_of_Stock,
    ROUND(Inventory_Value, 0)       AS Current_Inventory_Value
FROM inventory_data
WHERE Reorder_Flag = 'YES'
ORDER BY Weeks_of_Stock ASC;
