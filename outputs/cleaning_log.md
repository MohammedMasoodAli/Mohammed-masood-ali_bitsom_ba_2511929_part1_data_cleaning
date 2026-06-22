# Cleaning Log — Retail Order Data Cleaning Project

This log documents every issue found in `data/raw_orders.xlsx`, the cleaning actions
performed, the business rules applied, the assumptions made, and the limitations of
the process. The cleaned, analysis-ready output is `data/cleaned_orders.xlsx`.

Raw record count: **932**
Final cleaned record count: **912** (after removing 20 exact duplicate rows)

---

## 1. Issues Found

### 1.1 Text formatting issues
The following columns contained leading/trailing spaces, repeated internal spaces, and
inconsistent casing (UPPERCASE, lowercase, Title Case all mixed for the same value):
`customer_name`, `segment`, `region`, `category`, `sub_category`, `ship_mode`,
`payment_status`, `order_status`. Examples observed: `"  North "`, `"NORTH"`, `"north"`
all referring to the same region; `"Office  Supplies"` (double space) and
`"OFFICE SUPPLIES"` both referring to `Office Supplies`.

### 1.2 Date format issues
`order_date` and `ship_date` were stored in four different raw formats within the same
column: `DD Mon YYYY` (e.g. `21 Jul 2024`), ISO `YYYY-MM-DD`, US-style `MM/DD/YYYY`, and
`DD-MM-YYYY`. No genuinely missing or unparseable date values were found once all four
formats were accounted for, but **21 records** had a `ship_date` earlier than the
corresponding `order_date`, which is logically invalid.

### 1.3 Missing values
- `region`: 25 records missing
- `ship_mode`: 21 records missing
- `discount`: 18 records missing

### 1.4 Discount issues
- 18 missing discount values
- 15 negative discount values (e.g. `-0.19`, `-0.23`)
- 15 discount values above the allowed range (decimal values like `0.55`/`0.65` and
  percentage-formatted text such as `"70%"`, `"85%"`, which parse to 70%–85%)

### 1.5 Duplicate records
- **20 exact duplicate rows** — fully identical across every column
- **12 order_id values** appearing more than once with at least one differing field
  (conflicting duplicates) — for example the same `order_id` reported with two different
  `sales` totals or two different `order_status` values

### 1.6 Calculation mismatches
- 54 records where reported `sales` did not match `quantity × unit_price × (1 − discount)`
  within a ₹1 tolerance
- 54 records where reported `profit` did not match `sales − cost` within a ₹1 tolerance
- These mismatches were concentrated in records that also had invalid (negative or
  above-range) discount values, suggesting the original `sales`/`profit` figures were
  calculated upstream using the bad discount before validation

### 1.7 Order/payment status inconsistencies
`order_status` values (`Completed`, `Returned`, `Cancelled`) and `payment_status` values
(`Paid`, `Pending`, `Refunded`, `Failed`) were internally consistent in meaning but
suffered from the same casing/spacing issues as other text fields.

---

## 2. Cleaning Actions Performed

1. **Exact duplicates removed.** Rows that were 100% identical across all columns were
   reduced to a single copy (20 rows removed).
2. **Text standardization.** All affected text columns were trimmed, internal whitespace
   collapsed to a single space, and values converted to Title Case for consistency
   (e.g. `"  SMALL BUSINESS "` → `"Small Business"`).
3. **Date standardization.** All four raw date formats were parsed and converted to a
   single ISO format (`YYYY-MM-DD`) in both `order_date` and `ship_date`.
4. **Discount parsing.** Percentage-formatted text (`"70%"`) was converted to its decimal
   equivalent (`0.70`). All discount values were preserved in the `discount` column for
   audit purposes, and a new `cleaned_discount` column holds the validated, usable value.
5. **Calculated columns added** (see Section 4 below).
6. **Flag columns added** to make every cleaning decision visible and auditable:
   `region_was_missing`, `ship_mode_was_missing`, `discount_issue`, `date_issue`,
   `duplicate_status`, `sales_calc_mismatch`, `profit_calc_mismatch`, and an overall
   `data_quality_flag` (Clean / Warning / Invalid).

---

## 3. Business Rules Applied

| Rule Area | Action Taken |
|---|---|
| Missing `region` | Filled as `"Unknown"`; flagged via `region_was_missing = Yes` |
| Missing `ship_mode` | Filled as `"Unknown"`; flagged via `ship_mode_was_missing = Yes` |
| Missing `discount` | Treated as `0` because all other sales fields (`quantity`, `unit_price`, `sales`, `cost`) were present and valid for every record with a missing discount; flagged `discount_issue = Missing-Filled0` |
| Negative `discount` | Flagged invalid (`discount_issue = Negative-Invalid`); `cleaned_discount` set to `0` so downstream calculations are not distorted |
| `discount` above allowed range | Allowed range defined as **0%–50%**, based on the highest discount value seen among otherwise-consistent, "clean" records (25%) plus headroom. Values above 50% (including the `70%`/`85%` text values and the `55%`/`65%` decimal values) flagged invalid (`discount_issue = AboveRange-Invalid`); `cleaned_discount` set to `0` |
| Cancelled orders | Excluded from completed-sales pivot summaries via `order_status <> "Cancelled"` filter |
| Failed payments | Excluded from completed-sales pivot summaries via `payment_status <> "Failed"` filter |
| Refunded orders | Summarized separately in `pivot_summary.xlsx` (Refund/Cancel/Fail by Region sheet) rather than mixed into completed sales |
| `ship_date` before `order_date` | Flagged invalid (`date_issue = ShipBeforeOrder-Invalid`) and included in the overall `data_quality_flag = Invalid` |
| Exact duplicate rows | Removed (one copy retained) |
| Conflicting duplicate order IDs | **Not deleted.** All rows kept and flagged `duplicate_status = Conflicting-Duplicate-Flagged` for manual business review, per instruction not to silently delete conflicting records |

---

## 4. Calculated Columns Added (in `cleaned_orders.xlsx`)

| Column | Formula / Logic |
|---|---|
| `cleaned_discount` | `0` if discount is blank, negative, or above 50%; otherwise the original discount value |
| `calculated_sales` | `quantity × unit_price × (1 − cleaned_discount)` |
| `calculated_profit` | `calculated_sales − cost` |
| `profit_margin` | `calculated_profit ÷ calculated_sales` (0 if sales is 0) |
| `shipping_delay_days` | `ship_date − order_date` |
| `order_month` | Month number extracted from `order_date` |
| `order_year` | Year extracted from `order_date` |
| `data_quality_flag` | `Invalid` if any business-critical rule is violated (ship-before-order, invalid discount, conflicting duplicate); `Warning` if a non-critical issue was auto-corrected (missing region/ship_mode/discount filled, or a sales/profit mismatch vs. original); otherwise `Clean` |

All calculated columns are implemented as live Excel formulas in `cleaned_orders.xlsx`
(not hardcoded values), so the workbook recalculates automatically if source data is edited.

---

## 5. Assumptions Made

1. **Date format resolution.** The `/`-separated dates were assumed to be US-format
   `MM/DD/YYYY` because the first segment never exceeded 12 across the entire dataset.
   The `-`-separated (non-ISO) dates were assumed to be `DD-MM-YYYY` because the first
   segment reached as high as 31, which rules out a month-first interpretation.
2. **Allowed discount range.** No explicit policy threshold was provided, so 0%–50% was
   adopted as the business-reasonable range based on the distribution of otherwise-valid
   discount values in the dataset (max clean value observed: 25%).
3. **Missing discount → 0.** Per the business rule, this was only applied because every
   record with a missing discount had all other sales fields populated and valid.
4. **Conflicting duplicates were not auto-resolved.** Rather than guessing which version
   of a conflicting order is correct, every version is retained and flagged so a human
   reviewer can make the final call.
5. **Calculation mismatch tolerance.** A ±₹1 tolerance was used between reported and
   recalculated `sales`/`profit` to avoid flagging negligible floating-point rounding
   differences as mismatches.

---

## 6. Records Removed

- **20 records removed** — exact duplicate rows (100% identical across all columns).
  No other records were deleted; all other flagged issues (invalid discounts, date
  sequence problems, conflicting duplicates, missing values) were corrected or flagged
  in place rather than removed, per the instruction not to silently delete data.

## 7. Records Flagged

- **73 records flagged `Invalid`** (ship date before order date, invalid discount, or
  conflicting duplicate)
- **83 records flagged `Warning`** (missing value auto-filled, or sales/profit
  calculation mismatch versus the original reported figures)
- **756 records flagged `Clean`**
- Full breakdown is available in `outputs/data_quality_report.xlsx`.

## 8. Limitations of the Cleaning Process

1. Conflicting duplicate order IDs (12 sets / 24 records) were flagged but not resolved —
   determining which version is authoritative requires business context not present in
   the dataset (e.g. access to the source system of record).
2. The 0%–50% discount range and the ±₹1 calculation-mismatch tolerance are reasonable
   assumptions, not values confirmed by an official company policy document.
3. `customer_id` and `product_name` were not deduplicated or standardized beyond what was
   already consistent in the source data; no anomalies were found in these fields, but no
   reference master list was available to cross-check spelling variants.
4. The cleaning process did not attempt to impute a "true" value for invalid discounts
   beyond resetting them to 0 for calculation purposes — the original (invalid) value is
   preserved in the `discount` column for audit purposes.
