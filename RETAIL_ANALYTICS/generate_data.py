"""
generate_data.py
────────────────
Retail Analytics — Generic Edition
Generates 5 000 + transaction-level rows inspired by the Kaggle
"Sample Superstore" / "Retail Orders" dataset schema, extended with:
  • Sales Channel  (Online / In-Store / Wholesale / Marketplace)
  • Seasonal + channel-level noise
  • Inventory, Category KPI, and Monthly Trend summary CSVs

Run:
    python generate_data.py
Outputs to:  data/
"""

import pandas as pd
import numpy as np
import random
from datetime import datetime, timedelta
import os

np.random.seed(42)
random.seed(42)

os.makedirs("data", exist_ok=True)

# ── 1. MASTER PRODUCT CATALOGUE ───────────────────────────────────────────────
categories = {
    "Apparel – Tops":     ["APT-001","APT-002","APT-003","APT-004","APT-005"],
    "Apparel – Bottoms":  ["APB-001","APB-002","APB-003","APB-004"],
    "Outerwear":          ["OTW-001","OTW-002","OTW-003"],
    "Footwear":           ["FTW-001","FTW-002","FTW-003","FTW-004"],
    "Headwear":           ["HDW-001","HDW-002","HDW-003","HDW-004","HDW-005"],
    "Accessories":        ["ACC-001","ACC-002","ACC-003","ACC-004"],
}

sku_names = {
    "APT-001": "Classic Crew-Neck Tee",     "APT-002": "Oversized Drop-Shoulder Tee",
    "APT-003": "Printed Graphic Tee",       "APT-004": "Striped Polo Shirt",
    "APT-005": "Ribbed Sleeveless Vest",
    "APB-001": "Slim Fit Chinos",           "APB-002": "Cargo Jogger Pants",
    "APB-003": "Wide-Leg Track Pants",      "APB-004": "Denim Slim Jeans",
    "OTW-001": "Pullover Hoodie",           "OTW-002": "Zip-Up Sweatshirt",
    "OTW-003": "Coach Jacket",
    "FTW-001": "Low-Top Canvas Sneakers",   "FTW-002": "Chunky Sole Trainers",
    "FTW-003": "Slip-On Loafers",           "FTW-004": "High-Top Basketball Shoes",
    "HDW-001": "Structured Dad Cap",        "HDW-002": "Washed Bucket Hat",
    "HDW-003": "Knit Beanie",               "HDW-004": "Trucker Mesh Cap",
    "HDW-005": "Corduroy Flat-Brim Cap",
    "ACC-001": "Canvas Tote Bag",           "ACC-002": "Crossbody Sling Bag",
    "ACC-003": "Reversible Belt",           "ACC-004": "Patterned Sock 3-Pack",
}

base_price = {
    "APT-001":799,  "APT-002":999,  "APT-003":849,  "APT-004":1299, "APT-005":699,
    "APB-001":1499, "APB-002":1699, "APB-003":1599, "APB-004":1999,
    "OTW-001":2099, "OTW-002":1899, "OTW-003":2499,
    "FTW-001":1999, "FTW-002":2699, "FTW-003":1799, "FTW-004":3199,
    "HDW-001":599,  "HDW-002":649,  "HDW-003":549,  "HDW-004":599,  "HDW-005":699,
    "ACC-001":399,  "ACC-002":899,  "ACC-003":499,  "ACC-004":349,
}

cost_pct = 0.38   # COGS as % of MRP

# ── 2. SALES CHANNELS ─────────────────────────────────────────────────────────
# Each channel has a multiplier on base units and a typical discount profile
channels = {
    "Online":      {"unit_mult": 1.15, "disc_weights": [0.20, 0.35, 0.25, 0.20]},
    "In-Store":    {"unit_mult": 1.00, "disc_weights": [0.40, 0.30, 0.20, 0.10]},
    "Wholesale":   {"unit_mult": 1.45, "disc_weights": [0.05, 0.15, 0.40, 0.40]},
    "Marketplace": {"unit_mult": 0.85, "disc_weights": [0.15, 0.30, 0.30, 0.25]},
}
disc_options = [0.00, 0.05, 0.10, 0.15]
channel_list = list(channels.keys())

# ── 3. MONTHLY SEASONALITY (Jan–Dec) ─────────────────────────────────────────
seasonality = {
    1: 0.72, 2: 0.68, 3: 0.82, 4: 0.88,
    5: 0.95, 6: 1.12, 7: 1.28, 8: 1.22,
    9: 1.05, 10: 1.18, 11: 1.45, 12: 1.65,
}

# Category-level seasonality nudges
cat_season_nudge = {
    "Outerwear":         {11: 0.25, 12: 0.30, 1: 0.20, 2: 0.20},
    "Footwear":          {6: 0.10,  7: 0.15},
    "Accessories":       {11: 0.10, 12: 0.15},
    "Headwear":          {5: 0.05,  6: 0.05},
    "Apparel – Tops":    {},
    "Apparel – Bottoms": {},
}

# ── 4. GENERATE TRANSACTION-LEVEL SALES DATA ─────────────────────────────────
months = pd.date_range("2024-01-01", periods=12, freq="MS")
month_labels = [m.strftime("%b-%Y") for m in months]

# We generate multiple rows per (month, sku, channel) to reach 5 000 +
ORDERS_PER_CELL_RANGE = (3, 9)   # orders per month×sku×channel cell

sales_rows = []
order_id = 10001

for cat, skus in categories.items():
    nudge_dict = cat_season_nudge.get(cat, {})
    for sku in skus:
        price = base_price[sku]
        for ch_name, ch_cfg in channels.items():
            disc_weights = ch_cfg["disc_weights"]
            for i, month in enumerate(months):
                m = month.month
                seas = seasonality[m] + nudge_dict.get(m, 0)
                n_orders = random.randint(*ORDERS_PER_CELL_RANGE)
                for _ in range(n_orders):
                    units = max(1, int(
                        random.randint(8, 60)
                        * seas
                        * ch_cfg["unit_mult"]
                        * np.random.uniform(0.80, 1.20)
                    ))
                    disc = random.choices(disc_options, weights=disc_weights)[0]
                    net_price = round(price * (1 - disc), 2)
                    revenue = round(units * net_price, 2)
                    cogs    = round(units * price * cost_pct, 2)
                    gp      = round(revenue - cogs, 2)
                    order_date = month + timedelta(days=random.randint(0, 27))

                    sales_rows.append({
                        "Order_ID":      f"ORD-{order_id}",
                        "Order_Date":    order_date.strftime("%Y-%m-%d"),
                        "Month":         month_labels[i],
                        "Quarter":       f"Q{((m - 1) // 3) + 1}",
                        "Category":      cat,
                        "SKU_ID":        sku,
                        "Product_Name":  sku_names[sku],
                        "Sales_Channel": ch_name,
                        "Units_Sold":    units,
                        "Selling_Price": price,
                        "Discount_Pct":  disc,
                        "Net_Price":     net_price,
                        "Revenue":       revenue,
                        "COGS":          cogs,
                        "Gross_Profit":  gp,
                    })
                    order_id += 1

df_sales = pd.DataFrame(sales_rows)
print(f"Sales rows generated: {len(df_sales):,}")

# ── 5. INVENTORY DATA ─────────────────────────────────────────────────────────
inventory_rows = []
for cat, skus in categories.items():
    for sku in skus:
        sku_df = df_sales[df_sales["SKU_ID"] == sku]
        avg_monthly = sku_df.groupby("Month")["Units_Sold"].sum().mean()
        total_sold   = sku_df["Units_Sold"].sum()

        opening_stock = int(avg_monthly * random.uniform(3.0, 6.0))
        received      = int(avg_monthly * random.uniform(1.5, 3.5))
        units_sold_ytd = int(total_sold * random.uniform(0.55, 0.85))
        closing_stock  = max(0, opening_stock + received - units_sold_ytd)
        reorder_point  = int(avg_monthly * 1.5)
        reorder_flag   = "YES" if closing_stock < reorder_point else "NO"
        weeks_of_stock = round(closing_stock / (avg_monthly / 4.33), 1) if avg_monthly > 0 else 0
        sell_through   = round((units_sold_ytd / (opening_stock + received)) * 100, 1) \
                         if (opening_stock + received) > 0 else 0

        inventory_rows.append({
            "Category":              cat,
            "SKU_ID":                sku,
            "Product_Name":          sku_names[sku],
            "Opening_Stock":         opening_stock,
            "Units_Received":        received,
            "Total_Units_Available": opening_stock + received,
            "Units_Sold_YTD":        units_sold_ytd,
            "Closing_Stock":         closing_stock,
            "Reorder_Point":         reorder_point,
            "Reorder_Flag":          reorder_flag,
            "Weeks_of_Stock":        weeks_of_stock,
            "Sell_Through_Rate_Pct": min(sell_through, 99.9),
            "Unit_Cost":             round(base_price[sku] * cost_pct, 2),
            "Inventory_Value":       round(closing_stock * base_price[sku] * cost_pct, 2),
        })

df_inventory = pd.DataFrame(inventory_rows)

# ── 6. CATEGORY KPI SUMMARY ───────────────────────────────────────────────────
cat_kpi = df_sales.groupby("Category").agg(
    Total_Units    = ("Units_Sold",    "sum"),
    Total_Revenue  = ("Revenue",       "sum"),
    Total_COGS     = ("COGS",          "sum"),
    Total_GP       = ("Gross_Profit",  "sum"),
    Avg_Discount   = ("Discount_Pct",  "mean"),
    Num_SKUs       = ("SKU_ID",        "nunique"),
    Num_Orders     = ("Order_ID",      "nunique"),
).reset_index()
cat_kpi["Gross_Margin_Pct"]  = (cat_kpi["Total_GP"] / cat_kpi["Total_Revenue"] * 100).round(1)
cat_kpi["Revenue_per_SKU"]   = (cat_kpi["Total_Revenue"] / cat_kpi["Num_SKUs"]).round(0)
cat_kpi["Avg_Discount_Pct"]  = (cat_kpi["Avg_Discount"] * 100).round(1)
cat_kpi.drop(columns=["Avg_Discount"], inplace=True)
cat_kpi.rename(columns={"Total_GP": "Total_Gross_Profit"}, inplace=True)

# ── 7. MONTHLY TREND SUMMARY ──────────────────────────────────────────────────
monthly_trend = df_sales.groupby("Month").agg(
    Total_Units       = ("Units_Sold",   "sum"),
    Total_Revenue     = ("Revenue",      "sum"),
    Total_Gross_Profit= ("Gross_Profit", "sum"),
    Total_Orders      = ("Order_ID",     "nunique"),
).reset_index()

# Sort by calendar order
month_order = {v: k for k, v in enumerate(month_labels)}
monthly_trend["_sort"] = monthly_trend["Month"].map(month_order)
monthly_trend.sort_values("_sort", inplace=True)
monthly_trend.drop(columns=["_sort"], inplace=True)

monthly_trend["MoM_Revenue_Growth_Pct"] = (
    monthly_trend["Total_Revenue"].pct_change().mul(100).round(1)
)
monthly_trend["Gross_Margin_Pct"] = (
    monthly_trend["Total_Gross_Profit"] / monthly_trend["Total_Revenue"] * 100
).round(1)

# ── 8. CHANNEL KPI SUMMARY ────────────────────────────────────────────────────
channel_kpi = df_sales.groupby("Sales_Channel").agg(
    Total_Orders   = ("Order_ID",    "nunique"),
    Total_Units    = ("Units_Sold",  "sum"),
    Total_Revenue  = ("Revenue",     "sum"),
    Total_GP       = ("Gross_Profit","sum"),
    Avg_Discount   = ("Discount_Pct","mean"),
).reset_index()
channel_kpi["Gross_Margin_Pct"] = (channel_kpi["Total_GP"] / channel_kpi["Total_Revenue"] * 100).round(1)
channel_kpi["Avg_Discount_Pct"] = (channel_kpi["Avg_Discount"] * 100).round(1)
channel_kpi.drop(columns=["Avg_Discount"], inplace=True)
channel_kpi.rename(columns={"Total_GP": "Total_Gross_Profit"}, inplace=True)

# ── 9. SAVE ALL CSVs ──────────────────────────────────────────────────────────
df_sales.to_csv("data/sales_data.csv",      index=False)
df_inventory.to_csv("data/inventory_data.csv", index=False)
cat_kpi.to_csv("data/category_kpi.csv",     index=False)
monthly_trend.to_csv("data/monthly_trend.csv", index=False)
channel_kpi.to_csv("data/channel_kpi.csv",  index=False)

print(f"Category KPI rows:  {len(cat_kpi)}")
print(f"Monthly trend rows: {len(monthly_trend)}")
print(f"Channel KPI rows:   {len(channel_kpi)}")
print(f"Inventory rows:     {len(df_inventory)}")
print("\nCSVs saved to data/")
print(df_sales.head(3).to_string())
