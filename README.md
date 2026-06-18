# Part 1: Business Data Cleaning, Validation & Excel Reporting

**Student:** Kauseyo Basak | **ID:** bitsom_ba_2511071
**Course:** Business Analytics | **Assignment Part:** 1 of 4

---

## Problem Summary

A retail company exports order-level sales data from multiple internal systems. The raw dataset (`raw_orders.xlsx`, 932 rows × 21 columns) contained a range of data quality issues — inconsistent text formatting, multiple date formats, duplicate records, invalid discount values, sales/profit calculation mismatches, and order status inconsistencies. The goal of this part was to clean and validate that data, document every issue and decision, and produce summary reports ready for business review.

---

## Dataset Description

| Property | Value |
|---|---|
| File | `raw_orders.xlsx` |
| Rows | 932 |
| Columns | 21 |
| Key fields | order_id, order_date, ship_date, customer details, category, sales, cost, profit, discount, order_status, payment_status |
| Source | Instructor-provided via Google Drive |

---

## Tools Used

| Tool | Purpose |
|---|---|
| Python 3 | All cleaning, validation, and report generation |
| pandas | Data loading, manipulation, and pivot aggregations |
| openpyxl | Writing formatted Excel files (.xlsx) |
| matplotlib | Generating screenshot charts (PNG) |
| numpy | Numerical operations and conditional logic |

---

## Repository Structure

```
part1_data_cleaning/
├── data/
│   ├── raw_orders.xlsx          ← Original dataset, unchanged
│   └── cleaned_orders.xlsx      ← Cleaned, validated, enriched dataset
├── outputs/
│   ├── data_quality_report.xlsx ← 7-sheet quality report
│   ├── pivot_summary.xlsx       ← 6-sheet pivot report
│   └── cleaning_log.md          ← Full documentation of issues and decisions
├── screenshots/
│   ├── raw_data_preview.png
│   ├── cleaned_data_preview.png
│   ├── pivot_summary_1.png
│   └── pivot_summary_2.png
├── clean_orders.py              ← Python script (run this to reproduce all outputs)
└── README.md
```

---

## How to Run

```bash
pip install pandas openpyxl matplotlib numpy
python3 clean_orders.py
```

The script expects `data/raw_orders.xlsx` to be present and will produce all outputs automatically.

---

## Cleaning Steps Performed

| Step | Description |
|---|---|
| Text standardisation | Stripped leading/trailing spaces, collapsed double spaces, applied title-case, normalised variants (e.g. `EAST` → `East`, `Small  Business` → `Small Business`) |
| Date parsing | Parsed four date formats (DD Mon YYYY, MM/DD/YYYY, DD-MM-YYYY, YYYY-MM-DD) into a unified datetime column |
| shipping_delay_days | Computed as `ship_date − order_date` in days |
| Exact duplicate removal | 20 exact duplicate rows removed (keeping first occurrence) |
| Conflicting duplicate flagging | 24 records with the same `order_id` but different data were retained and flagged |
| Missing region / ship_mode | Filled with `Unknown` |
| Discount cleaning | Converted `%` strings to decimals, coerced to float, filled missing as 0 |
| Calculated columns | Added `cleaned_discount`, `calculated_sales`, `calculated_profit`, `profit_margin`, `order_month`, `order_year`, `data_quality_flag` |

---

## Business Rules Applied

| Rule | Action |
|---|---|
| Missing region | Filled as `Unknown`; flagged as `warning` |
| Missing ship_mode | Filled as `Unknown`; flagged as `warning` |
| Missing discount | Treated as 0 where all other sales fields are valid |
| Negative discount | Flagged as `invalid` |
| Discount > 100% | Flagged as `invalid` |
| Cancelled orders | Excluded from completed-sales pivot summaries |
| Failed payments | Excluded from completed-sales pivot summaries |
| Refunded / Returned | Separately summarised in pivot sheet "Issues by Region" |
| Ship date before order date | Flagged as `invalid` |

---

## Data Quality Issues Found

| Issue | Count |
|---|---|
| Missing region | 26 |
| Missing ship_mode | 22 |
| Missing discount | 18 |
| Exact duplicate rows | 40 (20 removed) |
| Conflicting duplicate order_ids | 24 flagged |
| Negative discount values | 15 |
| Ship date before order date | 22 |
| Sales calculation mismatches | 64 |
| Profit calculation mismatches | 64 |
| **Total invalid records** | **102** |
| **Total warning records** | **50** |
| **Total clean records** | **760** |

---

## Pivot Summary Reports

The file `outputs/pivot_summary.xlsx` contains six sheets, using only Completed + Paid orders for the main sales analysis:

| Sheet | Contents |
|---|---|
| Sales by Region | Sales and profit by region, sorted by sales descending |
| Sales by Category | Sales and profit by category and sub-category, sorted descending |
| Orders by Ship Mode | Order count by ship mode |
| Margin by Segment | Profit margin % by customer segment |
| Issues by Region | Cancelled / returned / failed / refunded orders by region |
| Monthly Sales Trend | Month-by-month sales and profit trend |

---

## Key Business Insights

- The dataset had significant data quality issues — approximately 17% of records (after deduplication) were either `invalid` or `warning`, indicating these records should not be used in business reporting without further review.
- Sales calculation mismatches in 64 records suggest the source system may apply additional adjustments (e.g. manual overrides or rounding) not captured in the discount field alone.
- 22 records had ship dates before their order dates, which is logistically impossible and points to data entry errors in the source systems.
- Negative discounts appear to be encoding errors — they inflate `calculated_sales` above the base price, which is not a valid business scenario.

---

## Assumptions

1. Date ambiguity (e.g. `05/08/2024`) resolved by trying `MM/DD/YYYY` first, consistent with the majority of unambiguous entries.
2. `calculated_sales` and `calculated_profit` use our cleaned discount value; these replace `sales`/`profit` in all pivot summaries.
3. Discount range [0, 1] is valid; anything outside is flagged.
4. Conflicting duplicate order_ids are retained (not deleted) since resolving them requires business confirmation.

---

## Known Limitations

- `product_name` was not normalised, as it is not used in any required pivot dimension.
- The date parser may occasionally misinterpret truly ambiguous dates — a confirmed format convention from the business would eliminate this risk.
- Sales/profit mismatches are flagged but not auto-corrected, as the root cause (manual override vs. discount rounding) is not determinable from the data alone.

---

## Screenshots

### Raw Data Preview
![Raw Data Preview](screenshots/raw_data_preview.png)

### Cleaned Data Preview
![Cleaned Data Preview](screenshots/cleaned_data_preview.png)

### Pivot Summary 1 — Sales & Profit by Region
![Pivot Summary 1](screenshots/pivot_summary_1.png)

### Pivot Summary 2 — Monthly Sales Trend
![Pivot Summary 2](screenshots/pivot_summary_2.png)
