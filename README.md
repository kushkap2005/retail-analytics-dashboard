# Retail-Analytics-Dashboard
# Retail Analytics Dashboard

A complete Retail Analytics and Business Intelligence project built using Python, SQL, Pandas, SQLite, and Excel Automation.

This project simulates a real-world retail analytics workflow by generating transaction-level retail data, storing it in a SQL database, performing KPI analysis, and creating a professional multi-sheet Excel dashboard.

---

# Project Overview

The project analyzes retail sales, inventory performance, sales channels, category performance, and monthly trends for FY 2024.

It includes:

- Synthetic retail transaction data generation
- SQLite database integration
- SQL KPI analysis queries
- Automated Excel dashboard generation
- Inventory and reorder analysis
- Sales channel performance analysis
- Monthly revenue and profit trends

---

# Technologies Used

- Python
- Pandas
- NumPy
- SQLite
- SQL
- OpenPyXL
- Excel Dashboard Automation

---

# Project Features

## Sales Analytics
- Revenue analysis
- Gross profit calculation
- Margin analysis
- Units sold tracking

## Inventory Analysis
- Reorder alerts
- Stock health monitoring
- Sell-through rate analysis
- Weeks of stock calculation

## Channel Performance
- Online vs In-Store vs Marketplace vs Wholesale analysis
- Revenue comparison
- Margin comparison
- Discount impact analysis

## Category KPIs
- Revenue by category
- Gross margin by category
- Revenue per SKU
- Top-performing categories

## Monthly Trend Analysis
- Month-over-month revenue growth
- Revenue trend visualization
- Profit trend analysis

## SQL Analytics
- KPI SQL query reference sheet
- Window functions
- Aggregation queries
- CASE WHEN analysis
- Business intelligence style reporting

---

# Project Structure

```plaintext
RETAIL_ANALYTICS/
│
├── data/
│   ├── sales_data.csv
│   ├── inventory_data.csv
│   ├── category_kpi.csv
│   ├── monthly_trend.csv
│   └── channel_kpi.csv
│
├── output/
│   └── Retail_Analytics_FY2024.xlsx
│
├── build_excel.py
├── generate_data.py
├── setup_db.py
├── kpi_queries.sql
├── retail_analytics.db
└── README.md
```

---

# Dashboard Sheets

The generated Excel workbook contains:

| Sheet Name | Description |
|---|---|
| 📊 Dashboard | Executive KPI dashboard |
| 📦 Sales Data | Transaction-level sales records |
| 🛒 Channel Analysis | Revenue and margin by channel |
| 📂 Category KPIs | Category-wise performance |
| 📈 Monthly Trend | Monthly revenue and profit trends |
| 📒 Inventory | Inventory health and reorder tracking |
| 🗄️ SQL Reference | SQL KPI query documentation |

---

# Workflow

## Step 1 — Generate Retail Data

Run:

```bash
python generate_data.py
```

This creates:
- Sales transactions
- Inventory datasets
- KPI summary CSVs
- Monthly trend datasets

---

## Step 2 — Create SQLite Database

Run:

```bash
python setup_db.py
```

This loads all CSV files into:
```plaintext
retail_analytics.db
```

---

## Step 3 — Generate Excel Dashboard

Run:

```bash
python build_excel.py
```

Final dashboard output:

```plaintext
output/Retail_Analytics_FY2024.xlsx
```

---

# SQL Concepts Used

- GROUP BY
- Aggregations
- Window Functions
- CASE WHEN
- Revenue & Margin Analysis
- KPI Reporting
- Trend Analysis

---

# Key Business KPIs

- Total Revenue
- Gross Profit
- Gross Margin %
- Total Orders
- Active SKUs
- Reorder Alerts
- Revenue by Category
- Revenue by Sales Channel
- Monthly Growth %

---

# Libraries Required

Install dependencies:

```bash
pip install pandas numpy openpyxl
```

---

# Sample Business Insights

- Identify top-performing product categories
- Detect low-stock inventory items
- Analyze channel-wise profitability
- Monitor seasonal sales trends
- Evaluate discount impact on margins

---

# Future Improvements

- Interactive Power BI integration
- Streamlit dashboard deployment
- Predictive sales forecasting
- Customer segmentation analysis
- Real-time database integration

---

# Author

Kushagra Kapoor

---

# Resume Keywords

Python • SQL • Pandas • Excel Automation • SQLite • Data Analytics • Business Intelligence • KPI Dashboard • Retail Analytics • OpenPyXL • Data Visualization
