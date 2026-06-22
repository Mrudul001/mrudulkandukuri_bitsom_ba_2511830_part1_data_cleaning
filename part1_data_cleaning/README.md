Part 1: Business Data Cleaning, Validation & Excel Reporting

1. Problem Summary

The company exports order-level sales data from multiple internal systems, and the export is
inconsistent: mixed text casing/spacing, four different date formats, duplicate and conflicting
records, missing values, invalid discounts, and sales/profit figures that don't always reconcile
with the underlying quantity/price/discount. This project cleans that raw export, applies agreed
business rules, documents every decision, and produces analysis-ready summary reports for
business review.

2. Dataset Description

- **Source:** `data/raw_orders.xlsx` — 932 order-level records, 21 columns (order/ship dates,
  customer, geography, product, ship mode, quantity/price/discount, sales/cost/profit, payment
  and order status).
- **Output:** `data/cleaned_orders.xlsx` — 912 records, 39 columns (cleaned fields + calculated
  columns + data-quality flags).

3. Tools Used

- **Python** (pandas) for multi-format date parsing, text standardization, and duplicate
  resolution logic.
- **openpyxl** to build the final Excel workbooks, including **live Excel formulas** for all
  calculated metrics (`cleaned_discount`, `calculated_sales`, `calculated_profit`,
  `profit_margin`, `shipping_delay_days`, `order_month`, `order_year`, and all quality flags), so
  the workbook remains auditable and recalculates if a raw value changes.
- **LibreOffice (headless)** to recalculate and verify all formulas with zero formula errors.

4. Cleaning Steps Performed

1. Trimmed/standardized all text fields (case, spacing) across 10 categorical columns.
2. Parsed `order_date` and `ship_date` from 4 different raw formats into one consistent date
   format.
3. Filled missing `region` / `ship_mode` with `"Unknown"` and flagged them.
4. Standardized `discount` (handling numeric, blank, negative, and percent-text values) into a
   new `cleaned_discount` column, flagging the reason wherever the raw value was invalid.
5. Removed 20 exact duplicate rows; kept and flagged 24 rows from 12 conflicting `order_id`
   groups for manual review instead of guessing which record is correct.
6. Added calculated columns: `calculated_sales`, `calculated_profit`, `profit_margin`,
   `shipping_delay_days`, `order_month`, `order_year`, plus a consolidated `data_quality_flag`
   (Clean / Warning / Invalid).

Full details are in [`outputs/cleaning_log.md`](outputs/cleaning_log.md).

5. Business Rules Applied

| Rule | Outcome |
|---|---|
| Missing region / ship_mode | Filled as `Unknown`, flagged |
| Missing discount | Treated as 0% |
| Negative / out-of-range discount (allowed range 0%–25%) | Flagged Invalid, reset to 0% for calculations |
| Cancelled orders | Excluded from completed sales |
| Failed payments | Excluded from completed sales |
| Refunded orders | Summarized separately |
| Ship date before order date | Flagged as invalid shipping record |

A record counts toward **completed sales** only when `order_status = Completed` **and**
`payment_status = Paid`.

6. Summary of Data Quality Issues Found

- 20 exact duplicate rows, 12 conflicting `order_id` groups (24 rows kept & flagged for review).
- 25 missing `region`, 21 missing `ship_mode` values (after de-dup), filled as `Unknown`.
- 30 invalid discounts (15 negative, 15 above the 25% allowed range) + 18 missing discounts.
- 21 records with `ship_date` earlier than `order_date`.
- 54 records where `calculated_sales`/`calculated_profit` don't reconcile with reported values.
- 2 records with an inconsistent order/payment status combination (`Completed` + not `Paid`).
- Final breakdown: **756 Clean / 83 Warning / 73 Invalid** out of 912 records.

Full breakdown with sheets per issue type: [`outputs/data_quality_report.xlsx`](outputs/data_quality_report.xlsx).

7. Summary of Final Pivot Reports

[`outputs/pivot_summary.xlsx`](outputs/pivot_summary.xlsx) contains, each with a chart and at
least two sheets sorted/filterable:

1. Sales & profit by region (sorted by total sales, descending)
2. Sales & profit by category and sub-category
3. Order count by ship mode (sorted descending)
4. Profit margin by customer segment
5. Refunded / cancelled / failed orders by region, plus a separate refunded-orders summary
6. Monthly sales trend (chronological)

8. Key Business Insights

- **Completed, paid sales total ₹60.1 lakh** with **₹17.7 lakh profit** (≈29.5% average margin).
- **South and West regions** lead in total sales (₹16.4L and ₹15.0L), but the **North and East**
  regions post slightly *higher* profit margins (~30%) despite lower volume — worth a pricing/cost
  review in South and West.
- **Technology** is the top-selling category (₹22.2L), ahead of Furniture and Office Supplies.
- **Machines and Binders** sub-categories carry the best margins (~32–35%); **Storage** has the
  weakest margin (~27%) despite high sales volume.
- **Home Office** customers have the best profit margin (30.3%) of any segment; **Small
  Business** has the highest sales volume but the lowest margin (28.6%).
- **Standard Class** is the most-used ship mode (242 orders); 21 orders have an unknown ship
  mode that should be corrected at the source.
- **₹6.8 lakh in sales sits in Refunded orders** (71 orders) and **145 orders were Cancelled** —
  both excluded from completed-sales figures but tracked separately for visibility.

9. Assumptions and Limitations

- `MM/DD/YYYY` slash dates were assumed US-style (month first); `DD-MM-YYYY` dash dates were
  assumed day-first — both confirmed by checking which position never exceeds 12 across the file.
- The 0%–25% "allowed discount range" is inferred from the data's natural distribution, not a
  documented policy, and should be confirmed with the business.
- Conflicting duplicate `order_id` records were **not** auto-resolved; they are flagged for human
  review since picking a "correct" version would require source-system context not present here.
- See [`outputs/cleaning_log.md`](outputs/cleaning_log.md) for the complete list of assumptions
  and limitations.

10. Screenshots

**Raw data before cleaning** — note the four different date formats in the same column:
![Raw data preview](screenshots/raw_data_preview.png)

**Cleaned data with calculated columns** — consistent dates, standardized discount, calculated
sales/profit/margin, and a data quality flag per record:
![Cleaned data preview](screenshots/cleaned_data_preview.png)

**Pivot summary — Sales & profit by region:**
![Pivot summary 1](screenshots/pivot_summary_1.png)

**Pivot summary — Monthly sales trend & order count by ship mode:**
![Pivot summary 2](screenshots/pivot_summary_2.png)
