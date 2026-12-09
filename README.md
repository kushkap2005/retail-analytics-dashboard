<p align="center">
  <img alt="Python" src="https://img.shields.io/badge/Python-3.9+-3776AB?logo=python&logoColor=white">
  <img alt="SQL" src="https://img.shields.io/badge/SQL-CTEs%20%C2%B7%20window%20functions-2F6FED">
  <img alt="SQLite" src="https://img.shields.io/badge/SQLite-database-003B57?logo=sqlite&logoColor=white">
  <img alt="Pandas" src="https://img.shields.io/badge/Pandas-analysis-150458?logo=pandas&logoColor=white">
  <img alt="Excel" src="https://img.shields.io/badge/Excel-openpyxl%20dashboard-217346?logo=microsoftexcel&logoColor=white">
  <img alt="Data" src="https://img.shields.io/badge/Data-synthetic-lightgrey">
</p>

<p align="center">
  <a href="#the-answer-in-brief">Answer</a> ·
  <a href="#what-the-data-shows">Findings</a> ·
  <a href="#how-it-works">How it works</a> ·
  <a href="#the-excel-dashboard">Dashboard</a> ·
  <a href="#sql-queries">SQL</a> ·
  <a href="#run-it">Run it</a> ·
  <a href="#limitations">Limitations</a>
</p>

# Retail Analytics Dashboard

> [!NOTE]
> All data is **synthetic**: one year (FY 2024) of order lines for a clothing and footwear retailer, created by `generate_data.py` with a fixed random seed. The seasonality, channel volumes and discount patterns are set inside the generator, so the findings below show the analysis working end to end, not discoveries about a real business.

## The business question

> Which categories, sales channels and months drive revenue and profit, how much do discounts cost in margin, and which products need restocking?

## The answer in brief

- **Wholesale brings in the most revenue but earns the lowest margin.** It is 32.5% of revenue at a 57.3% gross margin, with the highest average discount (10.8%). In-store earns the best margin (60.0%) with the lowest discount (5.0%).
- **Every 5 points of discount costs about 2 to 2.5 points of margin.** Gross margin falls from 62.0% on full-price orders to 55.3% at 15% off.
- **The second half of the year carries the business.** July to December is 59.8% of revenue, and December alone is the peak month.

| 7,236 order lines | 25 SKUs · 6 categories · 4 channels | ₹35.98 crore revenue | 58.6% gross margin |
|:---:|:---:|:---:|:---:|

## What the data shows

**By channel**

| Channel | Share of revenue | Gross margin | Average discount |
|---|---:|---:|---:|
| Wholesale | 32.5% | 57.3% | 10.8% |
| Online | 25.5% | 58.9% | 7.4% |
| In-store | 23.4% | 60.0% | 5.0% |
| Marketplace | 18.6% | 58.6% | 8.2% |

**By category:** Footwear is the largest (29.3% of revenue), followed by bottoms (20.5%) and outerwear (20.2%). Margins are almost identical across categories (58.5–58.7%) because the generator uses the same cost rate for every product, so only discounts move the margin.

**By month:** revenue is lowest in February (₹1.82 crore) and highest in December (₹4.77 crore). There is a mid-year peak in July and a dip in August–September.

**Discounts and margin**

| Discount | Gross margin |
|---|---:|
| None | 62.0% |
| 5% | 60.0% |
| 10% | 57.8% |
| 15% | 55.3% |

## How it works

```mermaid
flowchart LR
    G[generate_data.py<br/>synthetic order lines] --> C[(5 CSVs)]
    C --> D[setup_db.py<br/>load into SQLite]
    D --> Q[kpi_queries.sql<br/>9 KPI queries]
    C --> X[build_excel.py<br/>openpyxl]
    X --> W([7-sheet Excel dashboard])

    classDef io fill:#1f6feb,stroke:#1f6feb,color:#ffffff
    classDef step fill:#30363d,stroke:#8b949e,color:#ffffff
    classDef store fill:#8957e5,stroke:#8957e5,color:#ffffff
    class C store
    class G,D,Q,X step
    class W io
```

1. **Generate data:** 25 products across 6 categories, 4 sales channels and 12 months, with monthly seasonality, channel-level volume and discount patterns, and a 38% cost of goods.
2. **Summarise:** category, channel and monthly KPIs, plus an inventory table with reorder point, weeks of stock and sell-through rate.
3. **Query:** load everything into SQLite and run 9 KPI queries.
4. **Report:** build a formatted Excel workbook with charts, conditional formatting and a SQL reference sheet.

## The Excel dashboard

| Sheet | Contents |
|---|---|
| Dashboard | Headline KPIs with revenue and profit charts |
| Sales Data | All 7,236 order lines |
| Channel Analysis | Revenue, margin and discount by channel |
| Category KPIs | Revenue, margin and revenue per SKU by category |
| Monthly Trend | Monthly revenue, profit and month-on-month growth |
| Inventory | Stock levels, reorder flags, weeks of stock, sell-through |
| SQL Reference | The KPI queries, documented |

## SQL queries

`kpi_queries.sql` holds 9 queries: revenue and margin by category and by channel, a channel × category cross-tab, monthly trend with month-on-month growth (`LAG` window function), top 10 SKUs, inventory health tags (`CASE WHEN`), quarterly performance, discount impact by channel, and a reorder priority list.

## Run it

Requirements: Python 3.9+.

```bash
pip install pandas numpy openpyxl
cd RETAIL_ANALYTICS
python generate_data.py     # data/*.csv
python setup_db.py          # retail_analytics.db
python build_excel.py       # output/Retail_Analytics_FY2024.xlsx
sqlite3 retail_analytics.db < kpi_queries.sql
```

<details>
<summary><b>Project layout</b></summary>

```
RETAIL_ANALYTICS/
├── generate_data.py     synthetic order lines + summary CSVs
├── setup_db.py          loads the CSVs into SQLite
├── kpi_queries.sql      9 KPI queries
├── build_excel.py       builds the 7-sheet Excel dashboard
├── data/                sales, inventory, category, channel and monthly CSVs
└── output/              the Excel workbook
```

</details>

## Limitations

| Limitation | Why it matters |
|---|---|
| **Synthetic data** | Seasonality, channel volumes and discount mixes are set in the generator, so the findings mostly reflect those settings. |
| **Same cost rate for every product** | Category margins can't differ except through discounts. Real products have different costs. |
| **Inventory figures are not realistic** | Stock is generated separately from sales, so 24 of 25 SKUs are flagged for reorder, most of them at zero stock. The reorder logic works, but the stock numbers it runs on are not meaningful. |
| **Month-on-month growth in SQL query Q4** | Months are stored as text such as `Jan-2024`, so `ORDER BY Month` sorts them alphabetically and `LAG` compares the wrong months. The monthly trend in the CSV and Excel (calculated in Python) is correct. |
| **One year only** | No year-on-year comparison is possible. |

## Tech stack

Python · Pandas · NumPy · SQLite · SQL (CTEs, window functions, CASE WHEN) · openpyxl
