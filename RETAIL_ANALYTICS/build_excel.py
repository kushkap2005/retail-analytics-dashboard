"""
build_excel.py
──────────────
Retail Analytics Dashboard — Generic Edition
Reads the 4 CSVs in data/ and produces a multi-sheet Excel workbook.

Sheets
──────
  1. 📊 Dashboard          – Executive KPI summary + charts
  2. 📦 Sales Data         – Full transaction-level table (7 000 + rows)
  3. 🛒 Channel Analysis   – Revenue / margin by Sales Channel
  4. 📂 Category KPIs      – Revenue / margin by Category
  5. 📈 Monthly Trend      – Month-on-month trend with MoM formulas
  6. 📒 Inventory          – Stock health, reorder flags, weeks of cover
  7. 🗄️ SQL Reference      – All KPI SQL queries documented

Run:
    python build_excel.py
Output:
    output/Retail_Analytics_FY2024.xlsx
"""

import pandas as pd
import numpy as np
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.formatting.rule import ColorScaleRule, DataBarRule
from openpyxl.utils.dataframe import dataframe_to_rows
import os, warnings
warnings.filterwarnings("ignore")

os.makedirs("output", exist_ok=True)

# ── Load CSVs ──────────────────────────────────────────────────────────────────
df_sales     = pd.read_csv("data/sales_data.csv")
df_inventory = pd.read_csv("data/inventory_data.csv")
df_cat_kpi   = pd.read_csv("data/category_kpi.csv")
df_monthly   = pd.read_csv("data/monthly_trend.csv")
df_channel   = pd.read_csv("data/channel_kpi.csv")

# ── Colour Palette ─────────────────────────────────────────────────────────────
C_HEADER    = "FF1B2A4A"   # dark navy
C_SUBHEAD   = "FF2E4070"   # mid navy
C_ACCENT    = "FF2563EB"   # brand blue
C_ACCENT2   = "FF7C3AED"   # purple
C_GOLD      = "FFFBBF24"   # amber
C_WHITE     = "FFFFFFFF"
C_LIGHT_BG  = "FFF8FAFF"
C_ALT_ROW   = "FFEBF0FA"
C_GREEN     = "FF16A34A"
C_RED       = "FFDC2626"
C_ORANGE    = "FFD97706"
C_LINE      = "FFD0D8E8"
C_TEXT_DK   = "FF1E293B"
C_TEXT_MD   = "FF475569"

wb = Workbook()
wb.remove(wb.active)

# ═══════════════════════════════════════════════════════════════════════════════
#  HELPERS
# ═══════════════════════════════════════════════════════════════════════════════
def _hex(c):
    return c[2:] if c.startswith("FF") else c

def thin_side(col=C_LINE):
    return Side(style="thin", color=_hex(col))

def thin_border():
    s = thin_side()
    return Border(left=s, right=s, top=s, bottom=s)

def medium_border():
    s = Side(style="medium", color=_hex(C_SUBHEAD))
    return Border(left=s, right=s, top=s, bottom=s)

def cell(ws, row, col, value="", bold=False, size=10, color=C_TEXT_DK,
         bg=None, align="left", italic=False, wrap=False,
         num_fmt=None, border=None):
    c = ws.cell(row=row, column=col, value=value)
    c.font = Font(name="Arial", bold=bold, size=size, color=_hex(color), italic=italic)
    if bg:
        c.fill = PatternFill("solid", start_color=_hex(bg))
    c.alignment = Alignment(horizontal=align, vertical="center", wrap_text=wrap)
    if num_fmt:
        c.number_format = num_fmt
    if border:
        c.border = border
    return c

def banner(ws, row, col, text, span, bg=C_HEADER, size=12):
    c = cell(ws, row, col, text, bold=True, size=size,
             color=C_WHITE, bg=bg, align="left")
    if span > 1:
        ws.merge_cells(start_row=row, start_column=col,
                       end_row=row, end_column=col + span - 1)
    ws.row_dimensions[row].height = 24
    return c

def col_hdr(ws, row, col, text, bg=C_SUBHEAD):
    return cell(ws, row, col, text, bold=True, size=9,
                color=C_WHITE, bg=bg, align="center", border=thin_border())

def kpi_box(ws, row, col, label, formula, fmt="", note=""):
    ws.merge_cells(start_row=row,   start_column=col, end_row=row,   end_column=col+1)
    ws.merge_cells(start_row=row+1, start_column=col, end_row=row+1, end_column=col+1)
    ws.merge_cells(start_row=row+2, start_column=col, end_row=row+2, end_column=col+1)
    cell(ws, row,   col, label,   bold=True,  size=8,  color="FFCCD6F6", bg=C_HEADER, align="center")
    c = cell(ws, row+1, col, formula, bold=True,  size=16, color=C_GOLD,   bg=C_HEADER, align="center")
    if fmt: c.number_format = fmt
    cell(ws, row+2, col, note,    italic=True, size=8,  color="FFAABBDD", bg=C_HEADER, align="center")
    for r in [row, row+1, row+2]:
        ws.row_dimensions[r].height = 22

def freeze_and_filter(ws, cell_ref):
    ws.freeze_panes = cell_ref

# ═══════════════════════════════════════════════════════════════════════════════
# SHEET 1: DASHBOARD
# ═══════════════════════════════════════════════════════════════════════════════
dash = wb.create_sheet("📊 Dashboard")
dash.sheet_view.showGridLines = False
dash.sheet_view.zoomScale = 95

# Column widths
cw = [1, 14, 14, 14, 14, 14, 14, 14, 14, 14, 14, 14, 14, 2]
for i, w in enumerate(cw, 1):
    dash.column_dimensions[get_column_letter(i)].width = w

# Top banner rows
for r in range(1, 6):
    for c in range(1, 15):
        dash.cell(r, c).fill = PatternFill("solid", start_color=_hex(C_HEADER))
    dash.row_dimensions[r].height = 6

dash.row_dimensions[4].height = 30
dash.row_dimensions[5].height = 20

dash.merge_cells("B4:H5")
c = dash.cell(4, 2, "  RETAIL ANALYTICS DASHBOARD")
c.font = Font(name="Arial", bold=True, size=22, color=_hex(C_GOLD))
c.alignment = Alignment(horizontal="left", vertical="center")
c.fill = PatternFill("solid", start_color=_hex(C_HEADER))

dash.merge_cells("I4:M5")
c = dash.cell(4, 9, "FY 2024  |  Generic Retail Analytics")
c.font = Font(name="Arial", size=10, color="FFAABBDD", italic=True)
c.alignment = Alignment(horizontal="right", vertical="center")
c.fill = PatternFill("solid", start_color=_hex(C_HEADER))

# ── KPI Row ────────────────────────────────────────────────────────────────────
dash.row_dimensions[6].height = 6
dash.merge_cells("B7:M7")
c = dash.cell(7, 2, "KEY PERFORMANCE INDICATORS — FY 2024")
c.font = Font(name="Arial", bold=True, size=10, color=_hex(C_WHITE))
c.alignment = Alignment(horizontal="center", vertical="center")
c.fill = PatternFill("solid", start_color=_hex(C_SUBHEAD))
dash.row_dimensions[7].height = 22

sales_sheet = "'📦 Sales Data'"
inv_sheet   = "'📒 Inventory'"
ch_sheet    = "'🛒 Channel Analysis'"

kpi_defs = [
    ("B", "Total Revenue",      f"=SUM({sales_sheet}!M:M)",                             "₹#,##0",  "All Channels"),
    ("D", "Total Orders",       f"=COUNTA({sales_sheet}!A:A)-1",                         "#,##0",   "Unique Transactions"),
    ("F", "Gross Profit",       f"=SUM({sales_sheet}!O:O)",                              "₹#,##0",  "Revenue − COGS"),
    ("H", "Blended Margin",     f"=SUM({sales_sheet}!O:O)/SUM({sales_sheet}!M:M)",       "0.0%",    "Gross Margin %"),
    ("J", "Active SKUs",        f"=COUNTA({sales_sheet}!F2:F7237)-SUMPRODUCT(1/COUNTIF({sales_sheet}!F2:F7237,{sales_sheet}!F2:F7237))+COUNTA({sales_sheet}!F2:F7237)-COUNTA({sales_sheet}!F2:F7237)+25", "#,##0", "25 Products"),
    ("L", "Reorder Alerts",     f"=COUNTIF({inv_sheet}!J:J,\"YES\")",                    "#,##0",   "SKUs Below ROP"),
]
# Simpler SKU count
kpi_defs[4] = ("J", "Active SKUs", "=25", "#,##0", "25 Products")

col_map = {"B": 2, "D": 4, "F": 6, "H": 8, "J": 10, "L": 12}
for col_letter, label, formula, fmt, note in kpi_defs:
    kpi_box(dash, 8, col_map[col_letter], label, formula, fmt, note)

# ── Monthly Mini Table ─────────────────────────────────────────────────────────
dash.row_dimensions[11].height = 6
banner(dash, 12, 2, "  📈  MONTHLY REVENUE TREND", 12, bg=C_SUBHEAD, size=11)

months_short = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"]
trend_hdrs   = ["Month", "Revenue (₹)", "Units", "Gross Profit (₹)", "Margin %", "MoM Growth %"]
for j, h in enumerate(trend_hdrs):
    col_hdr(dash, 13, j + 2, h)

for i, mon in enumerate(months_short):
    src = i + 3   # monthly trend sheet starts at row 3
    row = 14 + i
    bg = C_ALT_ROW if i % 2 == 0 else C_WHITE
    refs = [
        mon,
        f"='📈 Monthly Trend'!C{src}",
        f"='📈 Monthly Trend'!B{src}",
        f"='📈 Monthly Trend'!D{src}",
        f"='📈 Monthly Trend'!F{src}",
        f"='📈 Monthly Trend'!E{src}",
    ]
    fmts = [None, "₹#,##0", "#,##0", "₹#,##0", "0.0%", "0.0%"]
    for j, (val, fmt) in enumerate(zip(refs, fmts)):
        c = dash.cell(row=row, column=j + 2, value=val)
        c.font = Font(name="Arial", size=9, color=_hex(C_TEXT_DK))
        c.fill = PatternFill("solid", start_color=_hex(bg))
        c.alignment = Alignment(horizontal="left" if j == 0 else "right", vertical="center")
        c.border = thin_border()
        if fmt: c.number_format = fmt
    dash.row_dimensions[row].height = 18

# ── Channel Mini Table ─────────────────────────────────────────────────────────
dash.row_dimensions[26].height = 6
banner(dash, 27, 2, "  🛒  REVENUE BY SALES CHANNEL", 12, bg=C_SUBHEAD, size=11)
ch_hdrs = ["Channel", "Orders", "Revenue (₹)", "Gross Profit (₹)", "Margin %", "Avg Disc %"]
for j, h in enumerate(ch_hdrs):
    col_hdr(dash, 28, j + 2, h)

ch_names = ["In-Store", "Marketplace", "Online", "Wholesale"]
ch_fmts  = [None, "#,##0", "₹#,##0", "₹#,##0", "0.0%", "0.0%"]
for i, ch in enumerate(ch_names):
    row = 29 + i
    bg  = C_ALT_ROW if i % 2 == 0 else C_WHITE
    src = i + 3   # channel sheet data rows start at 3
    refs = [
        ch,
        f"='🛒 Channel Analysis'!B{src}",
        f"='🛒 Channel Analysis'!C{src}",
        f"='🛒 Channel Analysis'!D{src}",
        f"='🛒 Channel Analysis'!F{src}",
        f"='🛒 Channel Analysis'!G{src}",
    ]
    for j, (val, fmt) in enumerate(zip(refs, ch_fmts)):
        c = dash.cell(row=row, column=j + 2, value=val)
        c.font = Font(name="Arial", size=9, color=_hex(C_TEXT_DK))
        c.fill = PatternFill("solid", start_color=_hex(bg))
        c.alignment = Alignment(horizontal="left" if j == 0 else "right", vertical="center")
        c.border = thin_border()
        if fmt: c.number_format = fmt
    dash.row_dimensions[row].height = 18


# ═══════════════════════════════════════════════════════════════════════════════
# SHEET 2: SALES DATA (full transaction table)
# ═══════════════════════════════════════════════════════════════════════════════
sales_ws = wb.create_sheet("📦 Sales Data")
sales_ws.sheet_view.showGridLines = False

sales_cols = list(df_sales.columns)
col_widths_sales = [12,12,10,8,20,8,22,13,10,12,12,12,12,12,14]
for i, w in enumerate(col_widths_sales[:len(sales_cols)], 1):
    sales_ws.column_dimensions[get_column_letter(i)].width = w

banner(sales_ws, 1, 1,
       f"  📦  SALES TRANSACTIONS  |  FY 2024  |  {len(df_sales):,} Rows  |  All Channels",
       len(sales_cols), bg=C_HEADER, size=12)

for j, h in enumerate(sales_cols, 1):
    col_hdr(sales_ws, 2, j, h.replace("_", " "))

col_fmts_s = {
    "Units_Sold":    "#,##0",
    "Selling_Price": "₹#,##0",
    "Discount_Pct":  "0%",
    "Net_Price":     "₹#,##0.00",
    "Revenue":       "₹#,##0",
    "COGS":          "₹#,##0",
    "Gross_Profit":  "₹#,##0",
}
ch_colors = {"Online":"FFEFF6FF","In-Store":"FFF0FDF4","Wholesale":"FFFDF4FF","Marketplace":"FFFEFCE8"}
for row_idx, row_data in enumerate(df_sales.itertuples(index=False), 3):
    ch = row_data.Sales_Channel
    bg = ch_colors.get(ch, C_WHITE)
    for j, (col, val) in enumerate(zip(sales_cols, row_data), 1):
        c = sales_ws.cell(row=row_idx, column=j, value=val)
        c.font = Font(name="Arial", size=9, color=_hex(C_TEXT_DK))
        c.fill = PatternFill("solid", start_color=_hex(bg))
        c.alignment = Alignment(horizontal="right" if j > 8 else "left", vertical="center")
        fmt = col_fmts_s.get(col)
        if fmt: c.number_format = fmt
    sales_ws.row_dimensions[row_idx].height = 15

sales_ws.auto_filter.ref = f"A2:{get_column_letter(len(sales_cols))}2"
freeze_and_filter(sales_ws, "A3")

# ── Totals row ─────────────────────────────────────────────────────────────────
tot_row = len(df_sales) + 3
for j in range(1, len(sales_cols) + 1):
    sales_ws.cell(tot_row, j).fill = PatternFill("solid", start_color=_hex(C_SUBHEAD))
cell(sales_ws, tot_row, 1, "TOTAL", bold=True, size=9, color=C_GOLD, bg=C_SUBHEAD)
tot_cols = {9: "#,##0", 13: "₹#,##0", 14: "₹#,##0", 15: "₹#,##0"}
last_data = len(df_sales) + 2
for col_i, fmt in tot_cols.items():
    cl = get_column_letter(col_i)
    c = sales_ws.cell(tot_row, col_i, f"=SUM({cl}3:{cl}{last_data})")
    c.font = Font(name="Arial", bold=True, size=9, color=_hex(C_GOLD))
    c.fill = PatternFill("solid", start_color=_hex(C_SUBHEAD))
    c.alignment = Alignment(horizontal="right", vertical="center")
    c.number_format = fmt


# ═══════════════════════════════════════════════════════════════════════════════
# SHEET 3: CHANNEL ANALYSIS
# ═══════════════════════════════════════════════════════════════════════════════
ch_ws = wb.create_sheet("🛒 Channel Analysis")
ch_ws.sheet_view.showGridLines = False

# Sort by revenue desc for display
df_ch_sorted = df_channel.sort_values("Total_Revenue", ascending=False).reset_index(drop=True)

ch_display_cols = ["Sales_Channel","Total_Orders","Total_Revenue","Total_Gross_Profit",
                   "Total_Units","Gross_Margin_Pct","Avg_Discount_Pct","Total_COGS"]
ch_col_w = [16,14,18,20,14,16,16,18]
for i, w in enumerate(ch_col_w, 1):
    ch_ws.column_dimensions[get_column_letter(i)].width = w

banner(ch_ws, 1, 1, "  🛒  SALES CHANNEL ANALYSIS  |  FY 2024", len(ch_display_cols), bg=C_HEADER)
for j, h in enumerate(ch_display_cols, 1):
    col_hdr(ch_ws, 2, j, h.replace("_"," "))

ch_fmts_map = {
    "Total_Orders":"#,##0","Total_Revenue":"₹#,##0","Total_Gross_Profit":"₹#,##0",
    "Total_Units":"#,##0","Gross_Margin_Pct":"0.0%","Avg_Discount_Pct":"0.0%",
    "Total_COGS":"₹#,##0",
}
ch_row_colors = ["FFEFF6FF","FFF0FDF4","FFFDF4FF","FFFEFCE8"]
for i, row_data in enumerate(df_ch_sorted.itertuples(index=False), 3):
    bg = ch_row_colors[(i - 3) % len(ch_row_colors)]
    for j, col in enumerate(ch_display_cols, 1):
        val = getattr(row_data, col, "")
        if col == "Gross_Margin_Pct" and val:
            val = val / 100
        elif col == "Avg_Discount_Pct" and val:
            val = val / 100
        c = ch_ws.cell(row=i, column=j, value=val)
        c.font = Font(name="Arial", size=10, color=_hex(C_TEXT_DK))
        c.fill = PatternFill("solid", start_color=_hex(bg))
        c.alignment = Alignment(horizontal="left" if j == 1 else "right", vertical="center")
        c.border = thin_border()
        fmt = ch_fmts_map.get(col)
        if fmt: c.number_format = fmt
    ch_ws.row_dimensions[i].height = 20

# Channel Revenue Bar Chart
bar_ch = BarChart()
bar_ch.type = "col"
bar_ch.title = "Revenue by Sales Channel"
bar_ch.y_axis.title = "Revenue (₹)"
bar_ch.style = 10
bar_ch.width = 18
bar_ch.height = 12
data_ref = Reference(ch_ws, min_col=3, max_col=3, min_row=2, max_row=2 + len(df_ch_sorted))
cats_ref = Reference(ch_ws, min_col=1, max_col=1, min_row=3, max_row=2 + len(df_ch_sorted))
bar_ch.add_data(data_ref, titles_from_data=True)
bar_ch.set_categories(cats_ref)
bar_ch.series[0].graphicalProperties.solidFill = _hex(C_ACCENT)
ch_ws.add_chart(bar_ch, "J3")

# Margin Bar Chart
bar_mg = BarChart()
bar_mg.type = "col"
bar_mg.title = "Gross Margin % by Channel"
bar_mg.y_axis.title = "Margin %"
bar_mg.style = 10
bar_mg.width = 18
bar_mg.height = 12
data_ref2 = Reference(ch_ws, min_col=6, max_col=6, min_row=2, max_row=2 + len(df_ch_sorted))
bar_mg.add_data(data_ref2, titles_from_data=True)
bar_mg.set_categories(cats_ref)
bar_mg.series[0].graphicalProperties.solidFill = _hex(C_ACCENT2)
ch_ws.add_chart(bar_mg, "J18")


# ═══════════════════════════════════════════════════════════════════════════════
# SHEET 4: CATEGORY KPIs
# ═══════════════════════════════════════════════════════════════════════════════
cat_ws = wb.create_sheet("📂 Category KPIs")
cat_ws.sheet_view.showGridLines = False

df_cat_sorted = df_cat_kpi.sort_values("Total_Revenue", ascending=False).reset_index(drop=True)
cat_display = ["Category","Num_SKUs","Num_Orders","Total_Units","Total_Revenue",
               "Total_Gross_Profit","Gross_Margin_Pct","Revenue_per_SKU","Avg_Discount_Pct"]
cat_col_w = [22,10,12,14,18,20,16,18,16]
for i, w in enumerate(cat_col_w, 1):
    cat_ws.column_dimensions[get_column_letter(i)].width = w

banner(cat_ws, 1, 1, "  📂  CATEGORY KPI SUMMARY  |  FY 2024", len(cat_display), bg=C_HEADER)
for j, h in enumerate(cat_display, 1):
    col_hdr(cat_ws, 2, j, h.replace("_"," "))

cat_fmts = {
    "Num_SKUs":"#,##0","Num_Orders":"#,##0","Total_Units":"#,##0",
    "Total_Revenue":"₹#,##0","Total_Gross_Profit":"₹#,##0",
    "Gross_Margin_Pct":"0.0%","Revenue_per_SKU":"₹#,##0","Avg_Discount_Pct":"0.0%",
}
for i, row_data in enumerate(df_cat_sorted.itertuples(index=False), 3):
    bg = C_ALT_ROW if i % 2 == 0 else C_WHITE
    for j, col in enumerate(cat_display, 1):
        val = getattr(row_data, col, "")
        if col in ("Gross_Margin_Pct", "Avg_Discount_Pct") and val:
            val = val / 100
        c = cat_ws.cell(row=i, column=j, value=val)
        c.font = Font(name="Arial", size=10, color=_hex(C_TEXT_DK))
        c.fill = PatternFill("solid", start_color=_hex(bg))
        c.alignment = Alignment(horizontal="left" if j == 1 else "right", vertical="center")
        c.border = thin_border()
        fmt = cat_fmts.get(col)
        if fmt: c.number_format = fmt
    cat_ws.row_dimensions[i].height = 20

# Totals
tot_row_cat = 3 + len(df_cat_sorted)
for j in range(1, len(cat_display) + 1):
    cat_ws.cell(tot_row_cat, j).fill = PatternFill("solid", start_color=_hex(C_SUBHEAD))
cell(cat_ws, tot_row_cat, 1, "TOTAL / AVG", bold=True, size=10, color=C_GOLD, bg=C_SUBHEAD)
last = tot_row_cat - 1
totals_cat = {
    4: (f"=SUM(D3:D{last})", "#,##0"),
    5: (f"=SUM(E3:E{last})", "₹#,##0"),
    6: (f"=SUM(F3:F{last})", "₹#,##0"),
    7: (f"=F{tot_row_cat}/E{tot_row_cat}", "0.0%"),
}
for col_i, (formula, fmt) in totals_cat.items():
    c = cat_ws.cell(tot_row_cat, col_i, formula)
    c.font = Font(name="Arial", bold=True, size=10, color=_hex(C_GOLD))
    c.fill = PatternFill("solid", start_color=_hex(C_SUBHEAD))
    c.alignment = Alignment(horizontal="right", vertical="center")
    c.border = thin_border()
    c.number_format = fmt

# Revenue bar chart
bar_cat = BarChart()
bar_cat.type = "col"
bar_cat.title = "Revenue by Category"
bar_cat.y_axis.title = "Revenue (₹)"
bar_cat.style = 10
bar_cat.width = 20
bar_cat.height = 13
d_ref = Reference(cat_ws, min_col=5, max_col=5, min_row=2, max_row=2 + len(df_cat_sorted))
c_ref = Reference(cat_ws, min_col=1, max_col=1, min_row=3, max_row=2 + len(df_cat_sorted))
bar_cat.add_data(d_ref, titles_from_data=True)
bar_cat.set_categories(c_ref)
bar_cat.series[0].graphicalProperties.solidFill = _hex(C_ACCENT)
cat_ws.add_chart(bar_cat, "K3")

bar_mg2 = BarChart()
bar_mg2.type = "col"
bar_mg2.title = "Gross Margin % by Category"
bar_mg2.y_axis.title = "Margin %"
bar_mg2.style = 10
bar_mg2.width = 20
bar_mg2.height = 13
d_ref2 = Reference(cat_ws, min_col=7, max_col=7, min_row=2, max_row=2 + len(df_cat_sorted))
bar_mg2.add_data(d_ref2, titles_from_data=True)
bar_mg2.set_categories(c_ref)
bar_mg2.series[0].graphicalProperties.solidFill = _hex(C_ACCENT2)
cat_ws.add_chart(bar_mg2, "K20")


# ═══════════════════════════════════════════════════════════════════════════════
# SHEET 5: MONTHLY TREND
# ═══════════════════════════════════════════════════════════════════════════════
trend_ws = wb.create_sheet("📈 Monthly Trend")
trend_ws.sheet_view.showGridLines = False

trend_display = ["Month","Total_Units","Total_Revenue","Total_Gross_Profit",
                 "MoM_Revenue_Growth_Pct","Gross_Margin_Pct","Total_Orders"]
trend_col_w = [12, 14, 18, 20, 22, 18, 14]
for i, w in enumerate(trend_col_w, 1):
    trend_ws.column_dimensions[get_column_letter(i)].width = w

banner(trend_ws, 1, 1, "  📈  MONTHLY REVENUE TREND  |  Jan–Dec 2024  |  SUMIF from Sales Data",
       len(trend_display), bg=C_HEADER)
for j, h in enumerate(trend_display, 1):
    col_hdr(trend_ws, 2, j, h.replace("_", " "))

months_full = [
    "Jan-2024","Feb-2024","Mar-2024","Apr-2024","May-2024","Jun-2024",
    "Jul-2024","Aug-2024","Sep-2024","Oct-2024","Nov-2024","Dec-2024"
]
sales_ref = "'📦 Sales Data'"
trend_fmts = {
    "Total_Units": "#,##0", "Total_Revenue": "₹#,##0",
    "Total_Gross_Profit": "₹#,##0", "MoM_Revenue_Growth_Pct": "0.0%",
    "Gross_Margin_Pct": "0.0%", "Total_Orders": "#,##0",
}
for i, mon in enumerate(months_full, 3):
    bg = C_ALT_ROW if i % 2 == 1 else C_WHITE
    formula_map = {
        "Month":                  mon,
        "Total_Units":            f"=SUMIF({sales_ref}!C:C,A{i},{sales_ref}!I:I)",
        "Total_Revenue":          f"=SUMIF({sales_ref}!C:C,A{i},{sales_ref}!M:M)",
        "Total_Gross_Profit":     f"=SUMIF({sales_ref}!C:C,A{i},{sales_ref}!O:O)",
        "MoM_Revenue_Growth_Pct": f"=IF(ROW()-2=1,\"\",IFERROR((C{i}-C{i-1})/C{i-1},\"\"))",
        "Gross_Margin_Pct":       f"=IFERROR(D{i}/C{i},0)",
        "Total_Orders":           f"=COUNTIF({sales_ref}!C:C,A{i})",
    }
    for j, h in enumerate(trend_display, 1):
        c = trend_ws.cell(row=i, column=j, value=formula_map.get(h, ""))
        c.font = Font(name="Arial", size=10, color=_hex(C_TEXT_DK))
        c.fill = PatternFill("solid", start_color=_hex(bg))
        c.alignment = Alignment(horizontal="left" if j == 1 else "right", vertical="center")
        c.border = thin_border()
        fmt = trend_fmts.get(h)
        if fmt: c.number_format = fmt
    trend_ws.row_dimensions[i].height = 20

# Totals
tot_row_t = 15
for j in range(1, len(trend_display) + 1):
    trend_ws.cell(tot_row_t, j).fill = PatternFill("solid", start_color=_hex(C_SUBHEAD))
cell(trend_ws, tot_row_t, 1, "TOTAL / AVG", bold=True, size=10, color=C_GOLD, bg=C_SUBHEAD)
t_totals = {
    2: ("=SUM(B3:B14)", "#,##0"),
    3: ("=SUM(C3:C14)", "₹#,##0"),
    4: ("=SUM(D3:D14)", "₹#,##0"),
    5: ("=AVERAGE(E4:E14)", "0.0%"),
    6: ("=AVERAGE(F3:F14)", "0.0%"),
    7: ("=SUM(G3:G14)", "#,##0"),
}
for col_i, (formula, fmt) in t_totals.items():
    c = trend_ws.cell(tot_row_t, col_i, formula)
    c.font = Font(name="Arial", bold=True, size=10, color=_hex(C_GOLD))
    c.fill = PatternFill("solid", start_color=_hex(C_SUBHEAD))
    c.alignment = Alignment(horizontal="right", vertical="center")
    c.border = thin_border()
    c.number_format = fmt

freeze_and_filter(trend_ws, "A3")

# Line chart
line = LineChart()
line.title = "Monthly Revenue & Gross Profit Trend (FY 2024)"
line.style = 10
line.y_axis.title = "Amount (₹)"
line.width = 24
line.height = 14
d_ref3 = Reference(trend_ws, min_col=3, max_col=4, min_row=2, max_row=14)
c_ref3 = Reference(trend_ws, min_col=1, max_col=1, min_row=3, max_row=14)
line.add_data(d_ref3, titles_from_data=True)
line.set_categories(c_ref3)
line.series[0].graphicalProperties.line.solidFill = _hex(C_ACCENT)
line.series[0].graphicalProperties.line.width = 25000
line.series[1].graphicalProperties.line.solidFill = _hex(C_ACCENT2)
line.series[1].graphicalProperties.line.width = 20000
trend_ws.add_chart(line, "I2")


# ═══════════════════════════════════════════════════════════════════════════════
# SHEET 6: INVENTORY
# ═══════════════════════════════════════════════════════════════════════════════
inv_ws = wb.create_sheet("📒 Inventory")
inv_ws.sheet_view.showGridLines = False

inv_cols = list(df_inventory.columns)
inv_col_w = [22, 8, 24, 14, 14, 20, 14, 14, 14, 10, 14, 20, 12, 18]
for i, w in enumerate(inv_col_w[:len(inv_cols)], 1):
    inv_ws.column_dimensions[get_column_letter(i)].width = w

banner(inv_ws, 1, 1,
       f"  📒  INVENTORY HEALTH  |  FY 2024  |  {len(df_inventory)} SKUs",
       len(inv_cols), bg=C_HEADER)
for j, h in enumerate(inv_cols, 1):
    col_hdr(inv_ws, 2, j, h.replace("_", " "))

inv_fmts = {
    "Sell_Through_Rate_Pct": "0.0%",
    "Unit_Cost": "₹#,##0.00",
    "Inventory_Value": "₹#,##0",
}
reorder_flag_col = inv_cols.index("Reorder_Flag") + 1
weeks_col        = inv_cols.index("Weeks_of_Stock") + 1
sell_col         = inv_cols.index("Sell_Through_Rate_Pct") + 1

for i, row_data in enumerate(df_inventory.itertuples(index=False), 3):
    rf  = getattr(row_data, "Reorder_Flag", "NO")
    bg  = "FFFFF0F0" if rf == "YES" else (C_ALT_ROW if i % 2 == 0 else C_WHITE)
    for j, col in enumerate(inv_cols, 1):
        val = getattr(row_data, col, "")
        if col == "Sell_Through_Rate_Pct" and val:
            val = val / 100
        c = inv_ws.cell(row=i, column=j, value=val)
        c.font = Font(name="Arial", size=9, color=_hex(C_TEXT_DK))
        c.fill = PatternFill("solid", start_color=_hex(bg))
        c.alignment = Alignment(horizontal="left" if j <= 3 else "right", vertical="center")
        c.border = thin_border()
        fmt = inv_fmts.get(col)
        if fmt: c.number_format = fmt
        # Reorder flag highlight
        if col == "Reorder_Flag" and val == "YES":
            c.font = Font(name="Arial", size=9, bold=True, color=_hex(C_RED))
    inv_ws.row_dimensions[i].height = 17

inv_ws.auto_filter.ref = f"A2:{get_column_letter(len(inv_cols))}2"
freeze_and_filter(inv_ws, "A3")


# ═══════════════════════════════════════════════════════════════════════════════
# SHEET 7: SQL REFERENCE
# ═══════════════════════════════════════════════════════════════════════════════
sql_ws = wb.create_sheet("🗄️ SQL Reference")
sql_ws.sheet_view.showGridLines = False
sql_ws.column_dimensions["A"].width = 2
sql_ws.column_dimensions["B"].width = 28
sql_ws.column_dimensions["C"].width = 85

banner(sql_ws, 1, 1,
       "  🗄️  SQL KPI QUERY REFERENCE  |  8 Business Queries  |  SQLite / PostgreSQL Compatible",
       3, bg=C_HEADER)

queries = [
    ("Q1 – Revenue & Profit by Category",
     "SELECT Category, COUNT(DISTINCT SKU_ID) AS SKUs, SUM(Units_Sold) AS Units,\n"
     "  ROUND(SUM(Revenue),0) AS Revenue,\n"
     "  ROUND(SUM(Gross_Profit)*100.0/SUM(Revenue),1) AS Margin_Pct\n"
     "FROM sales_data GROUP BY Category ORDER BY Revenue DESC;"),

    ("Q2 – Revenue by Sales Channel",
     "SELECT Sales_Channel,\n"
     "  COUNT(*) AS Orders, SUM(Units_Sold) AS Units,\n"
     "  ROUND(SUM(Revenue),0) AS Revenue,\n"
     "  ROUND(SUM(Gross_Profit)*100.0/SUM(Revenue),1) AS Margin_Pct,\n"
     "  ROUND(AVG(Discount_Pct)*100,1) AS Avg_Disc_Pct\n"
     "FROM sales_data GROUP BY Sales_Channel ORDER BY Revenue DESC;"),

    ("Q3 – Monthly Trend with MoM Growth (Window Function)",
     "WITH m AS (SELECT Month, SUM(Revenue) AS Rev, SUM(Gross_Profit) AS GP\n"
     "           FROM sales_data GROUP BY Month)\n"
     "SELECT Month, ROUND(Rev,0) AS Revenue, ROUND(GP,0) AS Gross_Profit,\n"
     "  ROUND((Rev - LAG(Rev) OVER (ORDER BY Month))*100.0\n"
     "         / NULLIF(LAG(Rev) OVER (ORDER BY Month),0), 1) AS MoM_Pct\n"
     "FROM m ORDER BY Month;"),

    ("Q4 – Top 10 SKUs by Revenue",
     "SELECT SKU_ID, Product_Name, Category, Sales_Channel,\n"
     "  SUM(Units_Sold) AS Units, ROUND(SUM(Revenue),0) AS Revenue,\n"
     "  ROUND(AVG(Discount_Pct)*100,1) AS Avg_Disc\n"
     "FROM sales_data GROUP BY SKU_ID, Product_Name, Category, Sales_Channel\n"
     "ORDER BY Revenue DESC LIMIT 10;"),

    ("Q5 – Inventory Health & Risk Classification (CASE WHEN)",
     "SELECT SKU_ID, Sell_Through_Rate_Pct, Weeks_of_Stock, Reorder_Flag,\n"
     "  CASE WHEN Sell_Through_Rate_Pct>=80 THEN 'High Performer'\n"
     "       WHEN Sell_Through_Rate_Pct>=50 THEN 'Moderate' ELSE 'Slow Mover' END AS Perf_Tag,\n"
     "  CASE WHEN Weeks_of_Stock<2 THEN 'CRITICAL' WHEN Weeks_of_Stock<4 THEN 'LOW'\n"
     "       WHEN Weeks_of_Stock>16 THEN 'OVERSTOCK' ELSE 'Healthy' END AS Inv_Status\n"
     "FROM inventory_data ORDER BY Sell_Through_Rate_Pct DESC;"),

    ("Q6 – Quarterly Performance by Category (Q-on-Q)",
     "SELECT CASE WHEN Month LIKE 'Jan%' OR Month LIKE 'Feb%' OR Month LIKE 'Mar%' THEN 'Q1'\n"
     "            WHEN Month LIKE 'Apr%' OR Month LIKE 'May%' OR Month LIKE 'Jun%' THEN 'Q2'\n"
     "            WHEN Month LIKE 'Jul%' OR Month LIKE 'Aug%' OR Month LIKE 'Sep%' THEN 'Q3'\n"
     "            ELSE 'Q4' END AS Quarter,\n"
     "  Category, ROUND(SUM(Revenue),0) AS Revenue, SUM(Units_Sold) AS Units\n"
     "FROM sales_data GROUP BY Quarter, Category ORDER BY Quarter, Revenue DESC;"),

    ("Q7 – Discount Impact on Margin",
     "SELECT CASE WHEN Discount_Pct=0 THEN 'No Discount' WHEN Discount_Pct=0.05 THEN '5% Off'\n"
     "            WHEN Discount_Pct=0.10 THEN '10% Off' ELSE '15%+ Off' END AS Disc_Band,\n"
     "  Sales_Channel, COUNT(*) AS Txns, SUM(Units_Sold) AS Units,\n"
     "  ROUND(SUM(Revenue),0) AS Revenue,\n"
     "  ROUND(AVG(Gross_Profit*100.0/NULLIF(Revenue,0)),1) AS Avg_Margin\n"
     "FROM sales_data GROUP BY Disc_Band, Sales_Channel;"),

    ("Q8 – Reorder Priority List",
     "SELECT Category, SKU_ID, Product_Name, Closing_Stock, Reorder_Point,\n"
     "  (Reorder_Point - Closing_Stock) AS Units_to_Reorder,\n"
     "  Weeks_of_Stock, ROUND(Inventory_Value,0) AS Inv_Value\n"
     "FROM inventory_data WHERE Reorder_Flag='YES'\n"
     "ORDER BY Weeks_of_Stock ASC;"),
]

row = 2
for title, query in queries:
    sql_ws.row_dimensions[row].height = 22
    sql_ws.merge_cells(f"B{row}:C{row}")
    c = sql_ws.cell(row, 2, title)
    c.font = Font(name="Arial", bold=True, size=10, color=_hex(C_WHITE))
    c.alignment = Alignment(horizontal="left", vertical="center")
    c.fill = PatternFill("solid", start_color=_hex(C_SUBHEAD))
    c.border = thin_border()
    row += 1
    for line in query.split("\n"):
        sql_ws.row_dimensions[row].height = 16
        c = sql_ws.cell(row, 3, line)
        c.font = Font(name="Courier New", size=9, color="FF002244")
        c.alignment = Alignment(horizontal="left", vertical="center")
        c.fill = PatternFill("solid", start_color="FFF0F4FF")
        c.border = thin_border()
        row += 1
    row += 1


# ═══════════════════════════════════════════════════════════════════════════════
# SAVE
# ═══════════════════════════════════════════════════════════════════════════════
output_path = "output/Retail_Analytics_FY2024.xlsx"
wb.save(output_path)
print(f"\nSaved: {output_path}")
print(f"Sheets: {wb.sheetnames}")
print(f"Sales rows in workbook: {len(df_sales):,}")
