# Business Data Cleaning, Validation & Excel Reporting

## 1. Problem Summary

A retail company exports order-level sales data from multiple internal systems. The
export combines inconsistent text formatting, mixed date formats, duplicate records,
missing values, invalid discounts, sales/profit calculation mismatches, and inconsistent
order/payment status labels. This project cleans and validates that data, documents
every issue and decision, and produces summary reports a business team can use for
review.

## 2. Dataset Description

- **Source file:** `data/raw_orders.xlsx` (932 order-level records, 21 columns, plus a
  `business_rules` reference sheet)
- **Columns:** order identifiers and dates, customer attributes (segment, region, state,
  city), product attributes (category, sub-category, product name), order attributes
  (ship mode, quantity, unit price, discount), financials (sales, cost, profit), and
  status fields (payment_status, order_status)
- **Output file:** `data/cleaned_orders.xlsx` (912 records after removing exact
  duplicates, with 19 additional calculated/flag columns)

## 3. Tools Used

- **Microsoft Excel / openpyxl** — workbook creation, formulas, conditional formatting,
  tables with sort/filter
- **Python (pandas)** — bulk text cleaning, date parsing, validation logic, and pivot
  aggregation used to verify the Excel formulas
- **LibreOffice (headless)** — formula recalculation and error-checking of all delivered
  workbooks (zero formula errors confirmed)

## 4. Cleaning Steps Performed

1. Removed 20 exact duplicate rows (kept one copy each)
2. Trimmed, collapsed whitespace, and standardized casing on all text fields
   (`customer_name`, `segment`, `region`, `state`, `city`, `category`, `sub_category`,
   `ship_mode`, `payment_status`, `order_status`)
3. Parsed four different raw date formats into a single consistent `YYYY-MM-DD` format
   for `order_date` and `ship_date`
4. Parsed percentage-text discount values (e.g. `"70%"`) into decimal form
5. Filled missing `region` and `ship_mode` values with `"Unknown"` and flagged them
6. Validated discount values against a 0%–50% allowed range; invalid values flagged and
   excluded from calculations (`cleaned_discount = 0`)
7. Flagged conflicting duplicate `order_id`s without deleting any of them
8. Added calculated columns: `cleaned_discount`, `calculated_sales`,
   `calculated_profit`, `profit_margin`, `shipping_delay_days`, `order_month`,
   `order_year`, `data_quality_flag`
9. Cross-checked reported `sales`/`profit` against recalculated values and flagged
   mismatches

Full step-by-step detail, including every assumption, is in
[`outputs/cleaning_log.md`](outputs/cleaning_log.md).

## 5. Business Rules Applied

| Rule Area | Action |
|---|---|
| Missing region / ship_mode | Filled as `Unknown`, flagged |
| Missing discount | Treated as `0` (all other sales fields were valid) |
| Negative / above-range discount | Flagged invalid, excluded from calculations |
| Cancelled orders / Failed payments | Excluded from completed-sales pivot summaries |
| Refunded orders | Summarized separately |
| Ship date earlier than order date | Flagged as an invalid shipping record |
| Exact duplicates | Removed |
| Conflicting duplicate order IDs | Flagged for manual review, not deleted |

## 6. Summary of Data Quality Issues Found

| Issue | Count |
|---|---|
| Exact duplicate rows | 20 |
| Duplicate order_ids with conflicting data | 12 sets (24 records) |
| Missing region | 25 |
| Missing ship_mode | 21 |
| Missing discount | 18 |
| Negative discount | 15 |
| Discount above allowed range | 15 |
| Ship date earlier than order date | 21 |
| Sales calculation mismatches | 54 |
| Profit calculation mismatches | 54 |
| **Final clean records** | **756** |
| **Final warning records** | **83** |
| **Final invalid records** | **73** |

Full detail across 9 report sheets is in
[`outputs/data_quality_report.xlsx`](outputs/data_quality_report.xlsx).

## 7. Summary of Final Pivot Reports

`outputs/pivot_summary.xlsx` contains 6 live, formula-driven summary tables (built on a
hidden `Data` sheet using `SUMIFS`/`COUNTIFS`, with sorting applied and Excel Tables/
AutoFilter enabled on every sheet):

1. **Sales & Profit by Region** — sorted descending by sales
2. **Sales & Profit by Category & Sub-Category** — sorted descending by sales, filterable
3. **Order Count by Ship Mode**
4. **Profit Margin by Customer Segment**
5. **Refunded / Cancelled / Failed Orders by Region** — separate from completed sales
6. **Monthly Sales Trend** (Jan 2024 – Oct 2025) — filterable by year/month

## 8. Key Business Insights

- The **South** region generated the highest completed sales (≈₹18.8L) and **North** the
  lowest among named regions (≈₹15.9L), with the `Unknown`-region bucket (filled from
  missing data) representing a small ≈₹2.4L slice that should be re-mapped once the
  source system issue is fixed.
- **Technology – Copiers** is the single highest-revenue sub-category, followed closely
  by **Furniture – Furnishings** and **Furniture – Chairs**.
- Profit margins are fairly consistent across regions and segments (roughly 27%–33%),
  suggesting margin is more a function of product mix than geography.
- **182 records** (Cancelled orders or Failed payments) were correctly excluded from the
  completed-sales totals — including these would have overstated revenue.
- 12 order_id sets (24 records) have conflicting duplicate data and need manual
  resolution with the source systems team before they can be trusted in reporting.

## 9. Assumptions and Limitations

- `/`-separated dates assumed `MM/DD/YYYY`; `-`-separated 2-digit dates assumed
  `DD-MM-YYYY` (both confirmed by checking the maximum value of the first date segment).
- Allowed discount range assumed to be 0%–50% in the absence of an official policy value.
- Conflicting duplicates were flagged, not auto-resolved — see
  [`outputs/cleaning_log.md`](outputs/cleaning_log.md) Section 8 for full limitations.

## 10. Screenshots

| File | Shows |
|---|---|
| `screenshots/raw_data_preview.png` | Raw dataset before cleaning |
| `screenshots/cleaned_data_preview.png` | Cleaned dataset with calculated columns |
| `screenshots/pivot_summary_1.png` | Sales & Profit by Region pivot |
| `screenshots/pivot_summary_2.png` | Sales & Profit by Category/Sub-Category pivot |

## Repository Structure

```
part1_data_cleaning/
├── data/
│   ├── raw_orders.xlsx
│   └── cleaned_orders.xlsx
├── outputs/
│   ├── data_quality_report.xlsx
│   ├── pivot_summary.xlsx
│   └── cleaning_log.md
├── screenshots/
│   ├── raw_data_preview.png
│   ├── cleaned_data_preview.png
│   ├── pivot_summary_1.png
│   └── pivot_summary_2.png
└── README.md
```
