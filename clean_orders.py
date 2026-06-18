"""
Part 1: Business Data Cleaning, Validation & Excel Reporting
Student: Kauseyo Basak | ID: bitsom_ba_2511071
"""

import os
import re
import warnings
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
import numpy as np
import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, numbers
)
from openpyxl.utils import get_column_letter
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.chart import BarChart, Reference, LineChart
from openpyxl.chart.series import DataPoint

warnings.filterwarnings("ignore")

# ============================================================
# SETUP DIRECTORY STRUCTURE
# ============================================================
BASE = os.path.dirname(os.path.abspath(__file__))
DATA_DIR        = os.path.join(BASE, "data")
OUTPUTS_DIR     = os.path.join(BASE, "outputs")
SCREENSHOTS_DIR = os.path.join(BASE, "screenshots")

for d in [DATA_DIR, OUTPUTS_DIR, SCREENSHOTS_DIR]:
    os.makedirs(d, exist_ok=True)

RAW_FILE     = os.path.join(DATA_DIR, "raw_orders.xlsx")
CLEANED_FILE = os.path.join(DATA_DIR, "cleaned_orders.xlsx")
DQ_REPORT    = os.path.join(OUTPUTS_DIR, "data_quality_report.xlsx")
PIVOT_FILE   = os.path.join(OUTPUTS_DIR, "pivot_summary.xlsx")
LOG_FILE     = os.path.join(OUTPUTS_DIR, "cleaning_log.md")

# ============================================================
# TASK 1: PRESERVE RAW DATA — Load without modifying
# ============================================================
print("\n" + "="*60)
print("TASK 1: Loading raw dataset")
print("="*60)

df_raw = pd.read_excel(RAW_FILE)
print(f"Raw dataset loaded: {df_raw.shape[0]} rows × {df_raw.shape[1]} columns")
print(f"Columns: {list(df_raw.columns)}")

df = df_raw.copy()  # All cleaning on this copy only

# ============================================================
# TASK 2: CLEAN TEXT FIELDS
# ============================================================
print("\n" + "="*60)
print("TASK 2: Cleaning text fields")
print("="*60)

TEXT_COLS = [
    'customer_name', 'segment', 'region', 'state', 'city',
    'category', 'sub_category', 'ship_mode', 'payment_status', 'order_status'
]

def clean_text(val):
    """Strip extra whitespace, collapse internal spaces, title-case."""
    if pd.isna(val):
        return val
    val = str(val).strip()
    val = re.sub(r'\s+', ' ', val)   # collapse multiple spaces
    return val.title()

# Special normalisation maps (catch variants that title-case alone won't unify)
NORMALISE = {
    'segment': {
        'Consumer': 'Consumer',
        'Corporate': 'Corporate',
        'Home Office': 'Home Office',
        'Small Business': 'Small Business',
    },
    'region': {
        'East': 'East', 'West': 'West',
        'North': 'North', 'South': 'South',
    },
    'category': {
        'Furniture': 'Furniture',
        'Technology': 'Technology',
        'Office Supplies': 'Office Supplies',
    },
    'ship_mode': {
        'Standard Class': 'Standard Class',
        'First Class': 'First Class',
        'Second Class': 'Second Class',
        'Same Day': 'Same Day',
    },
    'payment_status': {
        'Paid': 'Paid', 'Pending': 'Pending',
        'Failed': 'Failed', 'Refunded': 'Refunded',
    },
    'order_status': {
        'Completed': 'Completed', 'Cancelled': 'Cancelled',
        'Returned': 'Returned',
    },
}

for col in TEXT_COLS:
    df[col] = df[col].apply(clean_text)
    if col in NORMALISE:
        # Map any remaining variants by fuzzy-matching title-cased value
        norm_map = NORMALISE[col]
        def _norm(v, nm=norm_map):
            if pd.isna(v):
                return v
            # direct match first
            if v in nm:
                return nm[v]
            # try lower-stripped match
            for k in nm:
                if k.lower() == str(v).lower():
                    return nm[k]
            return v
        df[col] = df[col].apply(_norm)

print("Text cleaning complete.")
for col in ['segment', 'region', 'category', 'order_status', 'payment_status']:
    print(f"  {col}: {sorted(df[col].dropna().unique().tolist())}")

# ============================================================
# TASK 3: CLEAN AND VALIDATE DATES
# ============================================================
print("\n" + "="*60)
print("TASK 3: Cleaning and validating dates")
print("="*60)

DATE_FORMATS = [
    '%d %b %Y',   # 21 Jul 2024
    '%m/%d/%Y',   # 08/31/2024
    '%d-%m-%Y',   # 28-11-2024
    '%Y-%m-%d',   # 2024-05-24
    '%d/%m/%Y',   # 15/06/2024 (less common)
]

def parse_date_flexible(val):
    if pd.isna(val):
        return pd.NaT
    val_str = str(val).strip()
    for fmt in DATE_FORMATS:
        try:
            return pd.to_datetime(val_str, format=fmt)
        except (ValueError, TypeError):
            pass
    try:
        return pd.to_datetime(val_str, infer_datetime_format=True, dayfirst=True)
    except Exception:
        return pd.NaT

df['order_date'] = df['order_date'].apply(parse_date_flexible)
df['ship_date']  = df['ship_date'].apply(parse_date_flexible)

missing_order_date  = df['order_date'].isna().sum()
missing_ship_date   = df['ship_date'].isna().sum()
ship_before_order   = (
    df['ship_date'].notna() & df['order_date'].notna() &
    (df['ship_date'] < df['order_date'])
).sum()

df['shipping_delay_days'] = (df['ship_date'] - df['order_date']).dt.days

print(f"  Missing order_date: {missing_order_date}")
print(f"  Missing ship_date:  {missing_ship_date}")
print(f"  Ship before order:  {ship_before_order}")
print(f"  Negative delay days (ship < order): {(df['shipping_delay_days'] < 0).sum()}")

# ============================================================
# TASK 4: HANDLE DUPLICATES
# ============================================================
print("\n" + "="*60)
print("TASK 4: Identifying and handling duplicates")
print("="*60)

exact_dup_mask     = df.duplicated(keep=False)
exact_dup_count    = df.duplicated(keep='first').sum()
dup_order_id_mask  = df['order_id'].duplicated(keep=False) & ~exact_dup_mask
dup_order_id_count = df['order_id'].duplicated(keep=False).sum() - exact_dup_mask.sum()
dup_order_id_count = max(0, dup_order_id_count)

print(f"  Exact duplicate rows (total occurrences): {exact_dup_mask.sum()}")
print(f"  Exact duplicates to remove (keep first):  {exact_dup_count}")
print(f"  Duplicate order_id with conflicting data:  {dup_order_id_mask.sum()}")

# Remove exact duplicates; flag conflicting order_id duplicates
df_deduped = df.drop_duplicates(keep='first').copy()
conflict_ids = df_deduped[df_deduped['order_id'].duplicated(keep=False)]['order_id'].unique()

df_deduped['dup_flag'] = df_deduped['order_id'].isin(conflict_ids)

print(f"  Rows after removing exact duplicates: {len(df_deduped)}")
print(f"  Conflicting order_id records flagged: {df_deduped['dup_flag'].sum()}")

df = df_deduped.copy()

# ============================================================
# TASK 5: APPLY BUSINESS RULES
# ============================================================
print("\n" + "="*60)
print("TASK 5: Applying business rules")
print("="*60)

# 5a. Missing region / ship_mode → fill as Unknown
df['region']    = df['region'].fillna('Unknown')
df['ship_mode'] = df['ship_mode'].fillna('Unknown')

filled_region    = (df['region'] == 'Unknown').sum()
filled_ship_mode = (df['ship_mode'] == 'Unknown').sum()
print(f"  Filled missing region with 'Unknown': {filled_region}")
print(f"  Filled missing ship_mode with 'Unknown': {filled_ship_mode}")

# 5b. Clean discount: handle % strings, coerce, flag negatives/out-of-range
def clean_discount(val):
    if pd.isna(val):
        return np.nan
    val_str = str(val).strip()
    if val_str.endswith('%'):
        try:
            return float(val_str.replace('%', '')) / 100.0
        except ValueError:
            return np.nan
    try:
        return float(val_str)
    except (ValueError, TypeError):
        return np.nan

df['cleaned_discount'] = df['discount'].apply(clean_discount)

# Fill missing discount as 0 where all other sales fields are valid
valid_sales_mask = df['unit_price'].notna() & df['quantity'].notna() & df['sales'].notna()
df['cleaned_discount'] = df['cleaned_discount'].fillna(
    df['cleaned_discount'].where(~valid_sales_mask, 0)
)
df['cleaned_discount'] = df['cleaned_discount'].fillna(0)

neg_discount_mask      = df['cleaned_discount'] < 0
high_discount_mask     = df['cleaned_discount'] > 1
invalid_discount_mask  = neg_discount_mask | high_discount_mask

print(f"  Negative discount records flagged: {neg_discount_mask.sum()}")
print(f"  Discount > 100% flagged:           {high_discount_mask.sum()}")

# 5c. Ship date before order date flag
invalid_ship_mask = (
    df['ship_date'].notna() & df['order_date'].notna() &
    (df['ship_date'] < df['order_date'])
)
print(f"  Invalid ship dates (ship < order):  {invalid_ship_mask.sum()}")

# ============================================================
# TASK 6: CALCULATED COLUMNS
# ============================================================
print("\n" + "="*60)
print("TASK 6: Creating calculated columns")
print("="*60)

df['calculated_sales']  = (df['quantity'] * df['unit_price'] * (1 - df['cleaned_discount'])).round(2)
df['calculated_profit'] = (df['calculated_sales'] - df['cost']).round(2)
df['profit_margin']     = (df['calculated_profit'] / df['calculated_sales'].replace(0, np.nan)).round(4)

df['order_month'] = df['order_date'].dt.month
df['order_year']  = df['order_date'].dt.year

# Sales/profit mismatch check
sales_mismatch_mask  = abs(df['calculated_sales'] - df['sales']) > 0.5
profit_mismatch_mask = abs(df['calculated_profit'] - df['profit']) > 0.5

print(f"  Sales calculation mismatches detected:  {sales_mismatch_mask.sum()}")
print(f"  Profit calculation mismatches detected: {profit_mismatch_mask.sum()}")

# data_quality_flag
conditions = [
    invalid_discount_mask | invalid_ship_mask | sales_mismatch_mask | profit_mismatch_mask,
    df['dup_flag'] | (df['region'] == 'Unknown') | (df['ship_mode'] == 'Unknown'),
]
choices = ['invalid', 'warning']
df['data_quality_flag'] = np.select(conditions, choices, default='clean')

flag_counts = df['data_quality_flag'].value_counts()
print(f"\n  data_quality_flag distribution:")
for flag, cnt in flag_counts.items():
    print(f"    {flag}: {cnt}")

# ============================================================
# TASK 7: SAVE CLEANED ORDERS
# ============================================================
print("\n" + "="*60)
print("TASK 7: Saving cleaned_orders.xlsx")
print("="*60)

# Build a well-formatted Excel file
wb_clean = Workbook()
ws = wb_clean.active
ws.title = "cleaned_orders"

HEADER_FILL   = PatternFill("solid", fgColor="1F4E79")
HEADER_FONT   = Font(bold=True, color="FFFFFF", size=10)
ALT_FILL      = PatternFill("solid", fgColor="EBF3FB")
WARN_FILL     = PatternFill("solid", fgColor="FFF2CC")
INVALID_FILL  = PatternFill("solid", fgColor="FFDAD4")

cols = list(df.columns)
for c_idx, col_name in enumerate(cols, start=1):
    cell = ws.cell(row=1, column=c_idx, value=col_name)
    cell.font   = HEADER_FONT
    cell.fill   = HEADER_FILL
    cell.alignment = Alignment(horizontal='center', wrap_text=True)

for r_idx, row_data in enumerate(df.itertuples(index=False), start=2):
    flag = getattr(row_data, 'data_quality_flag', 'clean')
    row_fill = INVALID_FILL if flag == 'invalid' else (WARN_FILL if flag == 'warning' else (ALT_FILL if r_idx % 2 == 0 else None))
    for c_idx, val in enumerate(row_data, start=1):
        cell = ws.cell(row=r_idx, column=c_idx, value=val)
        if row_fill:
            cell.fill = row_fill
        cell.alignment = Alignment(horizontal='left')

# Auto-width
for col_cells in ws.columns:
    max_len = max((len(str(c.value)) if c.value else 0) for c in col_cells)
    ws.column_dimensions[get_column_letter(col_cells[0].column)].width = min(max_len + 2, 30)

wb_clean.save(CLEANED_FILE)
print(f"  Saved → {CLEANED_FILE}  ({len(df)} rows, {len(df.columns)} columns)")

# ============================================================
# TASK 8: DATA QUALITY REPORT
# ============================================================
print("\n" + "="*60)
print("TASK 8: Creating data_quality_report.xlsx")
print("="*60)

wb_dq = Workbook()

def style_sheet(ws, title_text):
    ws.sheet_view.showGridLines = True
    title_cell = ws.cell(row=1, column=1, value=title_text)
    title_cell.font = Font(bold=True, size=13, color="1F4E79")
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
    title_cell.alignment = Alignment(horizontal='center')

def add_table(ws, headers, data_rows, start_row=3):
    hfill = PatternFill("solid", fgColor="2E75B6")
    hfont = Font(bold=True, color="FFFFFF")
    for c, h in enumerate(headers, 1):
        cell = ws.cell(row=start_row, column=c, value=h)
        cell.fill = hfill
        cell.font = hfont
        cell.alignment = Alignment(horizontal='center')
    for r, row in enumerate(data_rows, start_row + 1):
        fill = PatternFill("solid", fgColor="DEEAF1") if r % 2 == 0 else None
        for c, val in enumerate(row, 1):
            cell = ws.cell(row=r, column=c, value=val)
            if fill:
                cell.fill = fill
    for col_cells in ws.columns:
        max_len = max((len(str(c.value or '')) for c in col_cells), default=10)
        ws.column_dimensions[get_column_letter(col_cells[0].column)].width = min(max_len + 4, 40)

# --- Sheet 1: Missing Value Summary ---
ws1 = wb_dq.active
ws1.title = "Missing Value Summary"
style_sheet(ws1, "Missing Value Summary")
raw_missing = df_raw.isnull().sum()
mv_rows = [(col, int(raw_missing[col]), f"{raw_missing[col]/len(df_raw)*100:.1f}%",
            "Filled with 'Unknown'" if col in ('region','ship_mode') else
            ("Treated as 0" if col == 'discount' else "No missing"))
           for col in df_raw.columns]
mv_rows = [r for r in mv_rows if r[1] > 0]
add_table(ws1, ["Column", "Missing Count", "Missing %", "Action Taken"], mv_rows)

# --- Sheet 2: Duplicate Summary ---
ws2 = wb_dq.create_sheet("Duplicate Summary")
style_sheet(ws2, "Duplicate Summary")
dup_rows = [
    ("Total rows in raw dataset", len(df_raw), "", ""),
    ("Exact duplicate rows (total occurrences)", int(exact_dup_mask.sum()), "", ""),
    ("Exact duplicate rows removed (keep first)", int(exact_dup_count), "", "Removed"),
    ("Duplicate order_id with conflicting data", int(df['dup_flag'].sum()), "", "Flagged for review"),
    ("Rows after deduplication", len(df), "", ""),
]
add_table(ws2, ["Metric", "Count", "Details", "Action"], dup_rows)

# --- Sheet 3: Invalid Discount Summary ---
ws3 = wb_dq.create_sheet("Invalid Discount Summary")
style_sheet(ws3, "Invalid Discount Summary")
pct_disc   = (df['discount'].apply(lambda x: '%' in str(x) if pd.notna(x) else False)).sum()
disc_rows  = [
    ("Negative discount values", int(neg_discount_mask.sum()), "Flagged as invalid"),
    ("Discount > 1 (>100%)", int(high_discount_mask.sum()), "Flagged as invalid"),
    ("Percentage string discounts (e.g. 70%)", int(pct_disc), "Converted to decimal"),
    ("Missing discount", int(df_raw['discount'].isna().sum()), "Treated as 0 where valid"),
    ("Total invalid discount records", int(invalid_discount_mask.sum()), "Flagged"),
]
add_table(ws3, ["Issue Type", "Count", "Action"], disc_rows)

# --- Sheet 4: Date Issue Summary ---
ws4 = wb_dq.create_sheet("Date Issue Summary")
style_sheet(ws4, "Date Issue Summary")
date_rows = [
    ("Multiple date formats detected", "Yes", "Unified to datetime"),
    ("Missing order_date", int(missing_order_date), "Flagged"),
    ("Missing ship_date", int(missing_ship_date), "Flagged"),
    ("Ship date before order date", int(invalid_ship_mask.sum()), "Flagged as invalid"),
    ("Negative shipping_delay_days", int((df['shipping_delay_days'] < 0).sum()), "Flagged as invalid"),
]
add_table(ws4, ["Issue", "Count / Status", "Action"], date_rows)

# --- Sheet 5: Order Status Issue Summary ---
ws5 = wb_dq.create_sheet("Order Status Issues")
style_sheet(ws5, "Order Status Issue Summary")
status_counts = df['order_status'].value_counts()
os_rows = [(s, int(c)) for s, c in status_counts.items()]
os_rows += [("Cancelled (excluded from sales summary)", int((df['order_status']=='Cancelled').sum()), ""),
            ("Failed payment (excluded from sales summary)", int((df['payment_status']=='Failed').sum()), ""),
            ("Refunded (separately summarised)", int((df['order_status']=='Returned').sum() + (df['payment_status']=='Refunded').sum()), "")]
add_table(ws5, ["Status", "Count", "Note"], os_rows)

# --- Sheet 6: Sales/Profit Mismatch ---
ws6 = wb_dq.create_sheet("Sales Profit Mismatch")
style_sheet(ws6, "Sales / Profit Calculation Mismatch Summary")
sm_rows = [
    ("Total records", len(df), ""),
    ("Sales calculation mismatches (>0.50 difference)", int(sales_mismatch_mask.sum()), "Original sales field differs from qty×price×(1-discount)"),
    ("Profit calculation mismatches (>0.50 difference)", int(profit_mismatch_mask.sum()), "Calculated profit differs from reported profit"),
    ("Records with either mismatch", int((sales_mismatch_mask | profit_mismatch_mask).sum()), "Flagged as invalid or warning"),
]
add_table(ws6, ["Metric", "Count", "Note"], sm_rows)

# --- Sheet 7: Final Record Count Summary ---
ws7 = wb_dq.create_sheet("Final Record Count")
style_sheet(ws7, "Clean vs Flagged Record Count")
final_rows = [
    ("Clean records", int((df['data_quality_flag'] == 'clean').sum()), ""),
    ("Warning records", int((df['data_quality_flag'] == 'warning').sum()), "Filled unknowns, conflicting duplicates"),
    ("Invalid records", int((df['data_quality_flag'] == 'invalid').sum()), "Negative discount, ship before order, calc mismatch"),
    ("Total records (post-deduplication)", len(df), ""),
    ("Exact duplicates removed", int(exact_dup_count), ""),
    ("Original raw records", len(df_raw), ""),
]
add_table(ws7, ["Category", "Count", "Notes"], final_rows)

wb_dq.save(DQ_REPORT)
print(f"  Saved → {DQ_REPORT}")

# ============================================================
# TASK 9: PIVOT SUMMARY REPORT
# ============================================================
print("\n" + "="*60)
print("TASK 9: Creating pivot_summary.xlsx")
print("="*60)

# Use only completed + paid records for main summaries
completed_mask = (df['order_status'] == 'Completed') & (df['payment_status'] == 'Paid')
df_valid = df[completed_mask].copy()

wb_piv = Workbook()

def write_pivot(ws, df_piv, start_row=1):
    hfill = PatternFill("solid", fgColor="1F4E79")
    hfont = Font(bold=True, color="FFFFFF")
    # header
    for c, col_name in enumerate(df_piv.reset_index().columns, 1):
        cell = ws.cell(row=start_row, column=c, value=col_name)
        cell.fill = hfill
        cell.font = hfont
        cell.alignment = Alignment(horizontal='center')
    # data
    for r, row in enumerate(df_piv.reset_index().itertuples(index=False), start_row + 1):
        fill = PatternFill("solid", fgColor="D9E1F2") if r % 2 == 0 else None
        for c, val in enumerate(row, 1):
            cell = ws.cell(row=r, column=c, value=round(val, 2) if isinstance(val, float) else val)
            if fill:
                cell.fill = fill
    for col_cells in ws.columns:
        mx = max((len(str(c.value or '')) for c in col_cells), default=8)
        ws.column_dimensions[get_column_letter(col_cells[0].column)].width = min(mx + 4, 35)

# Pivot 1: Sales & Profit by Region (sorted by sales desc)
piv1 = df_valid.groupby('region')[['calculated_sales','calculated_profit']].sum().sort_values('calculated_sales', ascending=False)
ws_p1 = wb_piv.active
ws_p1.title = "Sales by Region"
ws_p1.cell(row=1, column=1, value="Sales & Profit by Region (Completed+Paid orders, sorted by Sales)").font = Font(bold=True, size=12, color="1F4E79")
write_pivot(ws_p1, piv1, start_row=3)

# Pivot 2: Sales & Profit by Category and Sub-Category (sorted by sales desc)
piv2 = df_valid.groupby(['category','sub_category'])[['calculated_sales','calculated_profit']].sum().sort_values('calculated_sales', ascending=False)
ws_p2 = wb_piv.create_sheet("Sales by Category")
ws_p2.cell(row=1, column=1, value="Sales & Profit by Category and Sub-Category").font = Font(bold=True, size=12, color="1F4E79")
write_pivot(ws_p2, piv2, start_row=3)

# Pivot 3: Order Count by Ship Mode
piv3 = df_valid.groupby('ship_mode').agg(order_count=('order_id','count')).sort_values('order_count', ascending=False)
ws_p3 = wb_piv.create_sheet("Orders by Ship Mode")
ws_p3.cell(row=1, column=1, value="Order Count by Ship Mode").font = Font(bold=True, size=12, color="1F4E79")
write_pivot(ws_p3, piv3, start_row=3)

# Pivot 4: Profit Margin by Customer Segment
piv4 = df_valid.groupby('segment').apply(
    lambda x: pd.Series({
        'total_sales': x['calculated_sales'].sum(),
        'total_profit': x['calculated_profit'].sum(),
        'profit_margin_%': round(x['calculated_profit'].sum() / x['calculated_sales'].sum() * 100, 2)
    })
).sort_values('profit_margin_%', ascending=False)
ws_p4 = wb_piv.create_sheet("Margin by Segment")
ws_p4.cell(row=1, column=1, value="Profit Margin by Customer Segment").font = Font(bold=True, size=12, color="1F4E79")
write_pivot(ws_p4, piv4, start_row=3)

# Pivot 5: Refunded/Cancelled/Failed by Region
df_issues = df[
    (df['order_status'].isin(['Cancelled','Returned'])) |
    (df['payment_status'].isin(['Failed','Refunded']))
].copy()
df_issues['issue_type'] = 'Other'
df_issues.loc[df_issues['order_status'] == 'Cancelled', 'issue_type'] = 'Cancelled'
df_issues.loc[df_issues['order_status'] == 'Returned', 'issue_type'] = 'Returned'
df_issues.loc[df_issues['payment_status'] == 'Failed', 'issue_type'] = 'Failed Payment'
df_issues.loc[df_issues['payment_status'] == 'Refunded', 'issue_type'] = 'Refunded'
piv5 = df_issues.groupby(['region','issue_type']).size().unstack(fill_value=0)
ws_p5 = wb_piv.create_sheet("Issues by Region")
ws_p5.cell(row=1, column=1, value="Cancelled / Refunded / Failed Orders by Region").font = Font(bold=True, size=12, color="1F4E79")
write_pivot(ws_p5, piv5, start_row=3)

# Pivot 6: Monthly Sales Trend (sorted by year-month)
df_valid['year_month'] = df_valid['order_date'].dt.to_period('M').astype(str)
piv6 = df_valid.groupby('year_month')[['calculated_sales','calculated_profit']].sum().sort_index()
ws_p6 = wb_piv.create_sheet("Monthly Sales Trend")
ws_p6.cell(row=1, column=1, value="Monthly Sales Trend").font = Font(bold=True, size=12, color="1F4E79")
write_pivot(ws_p6, piv6, start_row=3)

wb_piv.save(PIVOT_FILE)
print(f"  Saved → {PIVOT_FILE}")

# ============================================================
# TASK 10: CLEANING LOG
# ============================================================
print("\n" + "="*60)
print("TASK 10: Writing cleaning_log.md")
print("="*60)

log_content = f"""# Data Cleaning Log — Part 1
**Student:** Kauseyo Basak | **ID:** bitsom_ba_2511071
**Dataset:** raw_orders.xlsx ({len(df_raw)} rows × {df_raw.shape[1]} columns)
**Date:** 2026-06-18

---

## Issues Found

### 1. Text Field Inconsistencies
The text fields `segment`, `region`, `category`, `sub_category`, `ship_mode`, `payment_status`, and `order_status` all contained significant inconsistencies. I found a mix of ALL CAPS versions (e.g. `EAST`, `FURNITURE`), lowercase versions (e.g. `east`, `consumer`), values with leading/trailing whitespace (e.g. `  Consumer `), double internal spaces (e.g. `Small  Business`, `Standard  Class`), and otherwise valid values that simply needed title-casing. The `customer_name`, `state`, and `city` fields also had whitespace issues.

### 2. Date Format Inconsistencies
Both `order_date` and `ship_date` used at least four different formats in the same column: `DD Mon YYYY` (e.g. 21 Jul 2024), `MM/DD/YYYY` (e.g. 08/31/2024), `DD-MM-YYYY` (e.g. 28-11-2024), and `YYYY-MM-DD` (e.g. 2024-05-24). This made direct date comparisons unreliable without normalisation.

- **Missing order_date:** {missing_order_date}
- **Missing ship_date:** {missing_ship_date}
- **Ship date before order date:** {invalid_ship_mask.sum()} records

### 3. Duplicate Records
- **Exact duplicate rows (total occurrences):** {int(exact_dup_mask.sum())}
- **Exact duplicates removed (keep first occurrence):** {int(exact_dup_count)}
- **Duplicate order_id values with conflicting data:** {int(df['dup_flag'].sum())} — these were retained and flagged rather than deleted, because the conflicting information may represent genuine data entry errors that require business review.

### 4. Discount Column Issues
The `discount` column was stored as an object type and contained four categories of problems:
- Negative values (e.g. -0.19, -0.23): {int(neg_discount_mask.sum())} records
- Percentage strings (e.g. `70%`, `85%`): converted to decimal equivalent
- Discount > 1 (i.e. > 100%): {int(high_discount_mask.sum())} records
- Missing values: {int(df_raw['discount'].isna().sum())} records — treated as 0 where all other sales fields were valid

### 5. Missing Values
- **region:** {int(df_raw['region'].isna().sum())} rows — filled with `Unknown`
- **ship_mode:** {int(df_raw['ship_mode'].isna().sum())} rows — filled with `Unknown`
- **discount:** {int(df_raw['discount'].isna().sum())} rows — filled with 0 where appropriate

### 6. Sales/Profit Calculation Mismatches
- **Sales mismatches:** {int(sales_mismatch_mask.sum())} records where `sales ≠ quantity × unit_price × (1 − discount)` by more than ₹0.50
- **Profit mismatches:** {int(profit_mismatch_mask.sum())} records where `profit ≠ calculated_sales − cost` by more than ₹0.50
These mismatches were flagged in `data_quality_flag` and in the data quality report. The recalculated values (`calculated_sales`, `calculated_profit`) are used in all downstream pivot summaries.

---

## Cleaning Actions Performed

| Step | Action |
|---|---|
| Text standardisation | Applied TRIM equivalent, collapsed double spaces, applied title-case, then normalised to canonical values using a lookup map |
| Date parsing | Tried four explicit date formats in order, with a fallback to pandas `infer_datetime_format` |
| shipping_delay_days | Calculated as `(ship_date − order_date).days` |
| Exact duplicates | Removed, keeping first occurrence |
| Conflicting duplicate order_ids | Retained with `dup_flag = True` |
| Missing region / ship_mode | Filled with `Unknown`, flagged as `warning` |
| Discount cleaning | Converted % strings, coerced to float, filled NaN as 0 |
| Negative / out-of-range discount | Flagged as `invalid` |
| Ship before order date | Flagged as `invalid` |
| Calculated columns | Added `cleaned_discount`, `calculated_sales`, `calculated_profit`, `profit_margin`, `shipping_delay_days`, `order_month`, `order_year`, `data_quality_flag` |

---

## Business Rules Applied

| Rule | Decision |
|---|---|
| Missing region | Filled as `Unknown`; flagged as `warning` |
| Missing ship_mode | Filled as `Unknown`; flagged as `warning` |
| Missing discount | Treated as 0 if other sales fields are valid |
| Negative discount | Flagged as `invalid` — not corrected, as the correct value is unknown |
| Discount > 100% | Flagged as `invalid` |
| Cancelled orders | Excluded from completed sales pivot summaries |
| Failed payments | Excluded from completed sales pivot summaries |
| Refunded/Returned orders | Separately summarised in "Issues by Region" pivot sheet |
| Ship date before order date | Flagged as `invalid`; shipping_delay_days will be negative |

---

## Assumptions Made

1. The `sales` column in the raw data was provided by the source system and may reflect manually entered values, hence discrepancies with `quantity × unit_price × (1 − discount)` are flagged rather than silently overwritten.
2. For the pivot summaries, `calculated_sales` and `calculated_profit` (our recalculated values) are used as they are more reliable than the raw `sales`/`profit` fields.
3. Discount values between 0 and 1 (exclusive) are treated as decimal proportions (e.g. 0.2 = 20%). Values exactly equal to 0 or 1 are also treated as valid.
4. When both `order_status = Cancelled` and `payment_status = Failed` apply to the same record, it is counted once in the issue summary.
5. Date ambiguity (e.g. `05/08/2024` could be 5 Aug or 8 May) was resolved by trying `MM/DD/YYYY` first, consistent with the majority of clearly unambiguous date entries in the dataset.

---

## Records Removed / Flagged

| Category | Count |
|---|---|
| Exact duplicates removed | {int(exact_dup_count)} |
| Conflicting duplicate order_ids flagged | {int(df['dup_flag'].sum())} |
| Records flagged as `invalid` | {int((df['data_quality_flag'] == 'invalid').sum())} |
| Records flagged as `warning` | {int((df['data_quality_flag'] == 'warning').sum())} |
| Records marked `clean` | {int((df['data_quality_flag'] == 'clean').sum())} |
| **Total records in cleaned_orders.xlsx** | **{len(df)}** |

---

## Limitations

- The date parsing heuristic may occasionally misinterpret ambiguous dates (e.g. `05/06/2024`). A business confirmation of the intended date format convention would eliminate this risk.
- Conflicting duplicate `order_id` records were retained rather than resolved, since resolving them would require domain knowledge about which version of the record is correct.
- The discount validity range was assumed to be [0, 1]. If the business allows promotional discounts above 100% (e.g. bundle deals), the upper-bound flag would need to be adjusted.
- `product_name` was not cleaned for inconsistencies, as it did not appear in any of the required pivot dimensions.
"""

with open(LOG_FILE, 'w') as f:
    f.write(log_content)
print(f"  Saved → {LOG_FILE}")

# ============================================================
# TASK 11: SCREENSHOTS (matplotlib charts saved as PNGs)
# ============================================================
print("\n" + "="*60)
print("TASK 11: Generating screenshots")
print("="*60)

# Screenshot 1: raw_data_preview.png
fig, ax = plt.subplots(figsize=(16, 4))
ax.axis('off')
preview_raw = df_raw.head(8).copy()
# shorten long columns for display
preview_raw = preview_raw[['order_id','order_date','ship_date','customer_name','segment','region','category','discount','order_status','payment_status']]
tbl = ax.table(
    cellText=preview_raw.values,
    colLabels=preview_raw.columns,
    cellLoc='left', loc='center'
)
tbl.auto_set_font_size(False)
tbl.set_fontsize(7.5)
tbl.scale(1, 1.5)
for (r, c), cell in tbl.get_celld().items():
    if r == 0:
        cell.set_facecolor('#1F4E79')
        cell.set_text_props(color='white', fontweight='bold')
    elif r % 2 == 0:
        cell.set_facecolor('#EBF3FB')
ax.set_title('Raw Data Preview (first 8 rows — selected columns)', fontsize=12, fontweight='bold', pad=10)
plt.tight_layout()
plt.savefig(os.path.join(SCREENSHOTS_DIR, 'raw_data_preview.png'), dpi=130, bbox_inches='tight')
plt.close()
print("  raw_data_preview.png saved")

# Screenshot 2: cleaned_data_preview.png
fig, ax = plt.subplots(figsize=(17, 4))
ax.axis('off')
preview_clean = df.head(8).copy()
preview_clean = preview_clean[['order_id','order_date','ship_date','segment','region','cleaned_discount','calculated_sales','calculated_profit','shipping_delay_days','data_quality_flag']]
preview_clean['order_date'] = preview_clean['order_date'].dt.strftime('%Y-%m-%d')
preview_clean['ship_date']  = preview_clean['ship_date'].dt.strftime('%Y-%m-%d')
tbl2 = ax.table(
    cellText=preview_clean.values,
    colLabels=preview_clean.columns,
    cellLoc='left', loc='center'
)
tbl2.auto_set_font_size(False)
tbl2.set_fontsize(7.5)
tbl2.scale(1, 1.5)
for (r, c), cell in tbl2.get_celld().items():
    if r == 0:
        cell.set_facecolor('#1F4E79')
        cell.set_text_props(color='white', fontweight='bold')
    else:
        flag_col = list(preview_clean.columns).index('data_quality_flag')
        flag_val = preview_clean.iloc[r-1]['data_quality_flag'] if r <= len(preview_clean) else ''
        if flag_val == 'invalid':
            cell.set_facecolor('#FFDAD4')
        elif flag_val == 'warning':
            cell.set_facecolor('#FFF2CC')
        elif r % 2 == 0:
            cell.set_facecolor('#EBF3FB')
ax.set_title('Cleaned Data Preview — with calculated columns and quality flags', fontsize=12, fontweight='bold', pad=10)
plt.tight_layout()
plt.savefig(os.path.join(SCREENSHOTS_DIR, 'cleaned_data_preview.png'), dpi=130, bbox_inches='tight')
plt.close()
print("  cleaned_data_preview.png saved")

# Screenshot 3: pivot_summary_1.png — Sales & Profit by Region (bar chart)
fig, ax = plt.subplots(figsize=(9, 5))
piv1_sorted = piv1.sort_values('calculated_sales', ascending=False)
x = range(len(piv1_sorted))
bars1 = ax.bar([i - 0.2 for i in x], piv1_sorted['calculated_sales']/1e6, width=0.4, label='Sales (₹M)', color='#2E75B6')
bars2 = ax.bar([i + 0.2 for i in x], piv1_sorted['calculated_profit']/1e6, width=0.4, label='Profit (₹M)', color='#70AD47')
ax.set_xticks(list(x))
ax.set_xticklabels(piv1_sorted.index, fontsize=10)
ax.set_ylabel('Amount (₹ Millions)', fontsize=10)
ax.set_title('Sales & Profit by Region\n(Completed + Paid Orders)', fontsize=13, fontweight='bold')
ax.legend(fontsize=9)
ax.yaxis.set_major_formatter(plt.FuncFormatter(lambda v, _: f'₹{v:.1f}M'))
for bar in bars1:
    ax.text(bar.get_x() + bar.get_width()/2, bar.get_height() + 0.01, f'₹{bar.get_height():.1f}M', ha='center', va='bottom', fontsize=7.5)
plt.tight_layout()
plt.savefig(os.path.join(SCREENSHOTS_DIR, 'pivot_summary_1.png'), dpi=130, bbox_inches='tight')
plt.close()
print("  pivot_summary_1.png saved")

# Screenshot 4: pivot_summary_2.png — Monthly Sales Trend (line chart)
fig, ax = plt.subplots(figsize=(12, 5))
months = piv6.index.tolist()
x_pos  = range(len(months))
ax.plot(x_pos, piv6['calculated_sales']/1e6, marker='o', color='#2E75B6', linewidth=2, label='Sales (₹M)')
ax.fill_between(x_pos, piv6['calculated_sales']/1e6, alpha=0.15, color='#2E75B6')
ax.plot(x_pos, piv6['calculated_profit']/1e6, marker='s', color='#70AD47', linewidth=2, linestyle='--', label='Profit (₹M)')
ax.set_xticks(list(x_pos))
ax.set_xticklabels(months, rotation=45, ha='right', fontsize=7)
ax.set_ylabel('Amount (₹ Millions)', fontsize=10)
ax.set_title('Monthly Sales & Profit Trend\n(Completed + Paid Orders)', fontsize=13, fontweight='bold')
ax.legend(fontsize=9)
ax.yaxis.set_major_formatter(plt.FuncFormatter(lambda v, _: f'₹{v:.1f}M'))
plt.tight_layout()
plt.savefig(os.path.join(SCREENSHOTS_DIR, 'pivot_summary_2.png'), dpi=130, bbox_inches='tight')
plt.close()
print("  pivot_summary_2.png saved")

# ============================================================
# FINAL SUMMARY
# ============================================================
print("\n" + "="*60)
print("ALL TASKS COMPLETE — Summary")
print("="*60)
print(f"  Raw records:           {len(df_raw)}")
print(f"  After deduplication:   {len(df)}")
print(f"  Clean records:         {int((df['data_quality_flag']=='clean').sum())}")
print(f"  Warning records:       {int((df['data_quality_flag']=='warning').sum())}")
print(f"  Invalid records:       {int((df['data_quality_flag']=='invalid').sum())}")
print(f"\n  Files produced:")
print(f"    {CLEANED_FILE}")
print(f"    {DQ_REPORT}")
print(f"    {PIVOT_FILE}")
print(f"    {LOG_FILE}")
print(f"    screenshots/ (4 PNG files)")
print("\nDone.")
