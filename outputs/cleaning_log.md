# Data Cleaning Log — Part 1
**Student:** Kauseyo Basak | **ID:** bitsom_ba_2511071
**Dataset:** raw_orders.xlsx (932 rows × 21 columns)
**Date:** 2026-06-18

---

## Issues Found

### 1. Text Field Inconsistencies
The text fields `segment`, `region`, `category`, `sub_category`, `ship_mode`, `payment_status`, and `order_status` all contained significant inconsistencies. I found a mix of ALL CAPS versions (e.g. `EAST`, `FURNITURE`), lowercase versions (e.g. `east`, `consumer`), values with leading/trailing whitespace (e.g. `  Consumer `), double internal spaces (e.g. `Small  Business`, `Standard  Class`), and otherwise valid values that simply needed title-casing. The `customer_name`, `state`, and `city` fields also had whitespace issues.

### 2. Date Format Inconsistencies
Both `order_date` and `ship_date` used at least four different formats in the same column: `DD Mon YYYY` (e.g. 21 Jul 2024), `MM/DD/YYYY` (e.g. 08/31/2024), `DD-MM-YYYY` (e.g. 28-11-2024), and `YYYY-MM-DD` (e.g. 2024-05-24). This made direct date comparisons unreliable without normalisation.

- **Missing order_date:** 0
- **Missing ship_date:** 0
- **Ship date before order date:** 21 records

### 3. Duplicate Records
- **Exact duplicate rows (total occurrences):** 40
- **Exact duplicates removed (keep first occurrence):** 20
- **Duplicate order_id values with conflicting data:** 24 — these were retained and flagged rather than deleted, because the conflicting information may represent genuine data entry errors that require business review.

### 4. Discount Column Issues
The `discount` column was stored as an object type and contained four categories of problems:
- Negative values (e.g. -0.19, -0.23): 15 records
- Percentage strings (e.g. `70%`, `85%`): converted to decimal equivalent
- Discount > 1 (i.e. > 100%): 0 records
- Missing values: 18 records — treated as 0 where all other sales fields were valid

### 5. Missing Values
- **region:** 26 rows — filled with `Unknown`
- **ship_mode:** 22 rows — filled with `Unknown`
- **discount:** 18 rows — filled with 0 where appropriate

### 6. Sales/Profit Calculation Mismatches
- **Sales mismatches:** 64 records where `sales ≠ quantity × unit_price × (1 − discount)` by more than ₹0.50
- **Profit mismatches:** 64 records where `profit ≠ calculated_sales − cost` by more than ₹0.50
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
| Exact duplicates removed | 20 |
| Conflicting duplicate order_ids flagged | 24 |
| Records flagged as `invalid` | 102 |
| Records flagged as `warning` | 50 |
| Records marked `clean` | 760 |
| **Total records in cleaned_orders.xlsx** | **912** |

---

## Limitations

- The date parsing heuristic may occasionally misinterpret ambiguous dates (e.g. `05/06/2024`). A business confirmation of the intended date format convention would eliminate this risk.
- Conflicting duplicate `order_id` records were retained rather than resolved, since resolving them would require domain knowledge about which version of the record is correct.
- The discount validity range was assumed to be [0, 1]. If the business allows promotional discounts above 100% (e.g. bundle deals), the upper-bound flag would need to be adjusted.
- `product_name` was not cleaned for inconsistencies, as it did not appear in any of the required pivot dimensions.
