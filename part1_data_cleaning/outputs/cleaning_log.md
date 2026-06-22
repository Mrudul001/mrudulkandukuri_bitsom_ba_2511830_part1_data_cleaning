# Cleaning Log — Retail Orders Dataset

**Source file:** `data/raw_orders.xlsx` (932 records, 21 columns)
**Output file:** `data/cleaned_orders.xlsx` (912 records, 39 columns)
**Tools used:** Python (pandas, openpyxl) to drive standardized, repeatable cleaning logic; final
calculated metrics (discount cleansing, sales, profit, margin, shipping delay, month/year, all
flags) were written as **live Excel formulas** inside `cleaned_orders.xlsx`, not hardcoded values,
so the workbook stays auditable and recalculates if a raw value is corrected. Text/date
standardization (multi-format parsing, case/space cleanup, duplicate resolution) was a one-time
transformation applied in Python because it required handling four different raw date formats and
inconsistent text casing that cannot be reliably expressed in a single Excel formula per cell.

---

## 1. Issues Found in Raw Data

1. **Text formatting inconsistencies** — mixed case (`HOME OFFICE`, `home office`, `Home Office`),
   leading/trailing spaces, and double spaces (`Small  Business`, `Office  Supplies`,
   `Standard  Class`) across `customer_name`, `segment`, `region`, `state`, `city`, `category`,
   `sub_category`, `ship_mode`, `payment_status`, `order_status`.
2. **Date format inconsistencies** — `order_date` and `ship_date` each appear in four different
   formats within the same column: `DD Mon YYYY` (e.g. `21 Jul 2024`), `MM/DD/YYYY`
   (e.g. `08/31/2024`), `DD-MM-YYYY` (e.g. `28-11-2024`), and `YYYY-MM-DD` (e.g. `2024-05-24`).
3. **Missing values** — `region` missing in 26 records, `ship_mode` missing in 22 records,
   `discount` missing in 18 records.
4. **Invalid discount values** — discount stored as a mixed-type column: numeric fractions,
   negative values (e.g. `-0.24`), and text percentages (e.g. `"70%"`, `"85%"`) that fall well
   outside the normal 0%–25% range seen in the rest of the data.
5. **Duplicate records** — 20 exact full-row duplicates, and 31 `order_id` values that appear more
   than once in the file, of which 12 have conflicting data (different sales/profit/dates) under
   the same `order_id`.
6. **Calculation mismatches** — for 54 records, `quantity x unit_price x (1 - discount)` does not
   reconcile with the reported `sales` value (and consequently `profit`), independent of whether
   the discount itself was valid.
7. **Order status inconsistency** — 2 records show `order_status = Completed` while
   `payment_status` is not `Paid` (e.g. `Failed`), which is not logically possible for a genuinely
   completed/paid order.
8. **Shipping inconsistency** — 22 records (21 after duplicate removal) have a `ship_date` earlier
   than `order_date`, which is not physically possible.

---

## 2. Cleaning Actions Performed

| Field(s) | Action |
|---|---|
| `customer_name`, `segment`, `region`, `state`, `city`, `category`, `sub_category`, `ship_mode`, `payment_status`, `order_status` | Trimmed leading/trailing spaces, collapsed multiple internal spaces to one, standardized to Title Case. |
| `order_date`, `ship_date` | Parsed against four known raw formats (`%d %b %Y`, `%m/%d/%Y`, `%d-%m-%Y`, `%Y-%m-%d`) and rewritten as a single standard Excel date (`yyyy-mm-dd`). |
| `region` | Missing values filled with `"Unknown"`; flagged in `region_filled_flag`. |
| `ship_mode` | Missing values filled with `"Unknown"`; flagged in `ship_mode_filled_flag`. |
| `discount` | Original value preserved as `discount_raw`. A new `cleaned_discount` formula column converts percentage-text to decimal, resets negative or out-of-range values to 0, and resets missing values to 0 — with the reason recorded in `discount_issue_flag`. |
| Exact duplicate rows | Removed (kept first occurrence). 20 rows removed. |
| Conflicting `order_id` duplicates | **Not deleted.** Kept in the cleaned file and marked `duplicate_status = "Conflicting - Review Required"` for manual reconciliation. |

---

## 3. Business Rules Applied

| Rule | Implementation |
|---|---|
| Missing region | Filled as `"Unknown"`; flagged in quality report (25 records after de-dup). |
| Missing ship_mode | Filled as `"Unknown"`; flagged in quality report (21 records after de-dup). |
| Missing discount | Treated as 0 (quantity, unit price and cost were valid/non-null for all such records). |
| Negative discount | Flagged as **Invalid** (`discount_issue_flag`), `cleaned_discount` reset to 0. |
| Discount above allowed range (> 25%) | Flagged as **Invalid**, `cleaned_discount` reset to 0. Allowed range of 0%–25% was derived from the natural distribution of valid discount values in the data (0, 5%, 10%, 15%, 20%, 25%); values such as 55%, 65%, 70%, 85% sit far outside this pattern and are treated as data entry/corruption errors. |
| Cancelled orders | Excluded from the completed sales summary via `included_in_completed_sales` (requires `order_status = Completed` **and** `payment_status = Paid`). |
| Failed payments | Excluded from the completed sales summary by the same rule above. |
| Refunded orders | Summarized separately in `pivot_summary.xlsx` ("Refunded Orders Summary" sheet) regardless of order status. |
| Ship date before order date | Flagged **Invalid** in `shipping_issue_flag`; `shipping_delay_days` is still calculated (and will be negative) so the size of the problem is visible. |

`included_in_completed_sales = Yes` only when `order_status = "Completed"` **and**
`payment_status = "Paid"`. This single rule simultaneously satisfies the cancelled-order rule,
the failed-payment rule, and excludes `Returned` orders, while the 2 inconsistent
"Completed + not Paid" records are correctly kept out of the completed sales figure and flagged
separately under `order_status_inconsistency_flag`.

---

## 4. Assumptions Made

- Slash-formatted dates (`MM/DD/YYYY`) were assumed to be US month/day order because no value
  in the first position ever exceeded 12 across the dataset, while dash-formatted dates
  (`DD-MM-YYYY`) were assumed day/month order because values above 12 do appear in the first
  position there.
- The 0%–25% allowed discount range is a working assumption based on the observed data
  distribution, not a value supplied by the business; it should be confirmed with stakeholders.
- Invalid/missing discounts are reset to 0% rather than dropped or estimated, so that
  `calculated_sales` always remains a defined, auditable number. The original raw value is kept
  in `discount_raw` for review.
- A record is treated as "completed and contributing to sales" only when both `order_status`
  and `payment_status` agree (`Completed` + `Paid`). `Pending` payment on a `Completed` order is
  treated as not yet contributing to finalized completed sales.
- For conflicting duplicate `order_id` groups, no record was assumed to be "the correct one" —
  both versions are retained and flagged for human review rather than guessed at.

---

## 5. Records Removed

- **20** exact full-row duplicate records removed from `cleaned_orders.xlsx` (first occurrence of
  each kept). Raw values remain untouched in `raw_orders.xlsx`.

## 6. Records Flagged (not removed)

- **24** rows belonging to **12** conflicting `order_id` groups — kept, marked
  `duplicate_status = "Conflicting - Review Required"`.
- **30** rows with an invalid discount (15 negative + 15 above allowed range).
- **18** rows with a missing discount, filled as 0.
- **21** rows with `ship_date` earlier than `order_date`.
- **54** rows where `calculated_sales` and/or `calculated_profit` do not reconcile with the
  originally reported `sales`/`profit` by more than ₹1.
- **2** rows with an order-status/payment-status inconsistency.
- Overall: **756 Clean**, **83 Warning**, **73 Invalid** out of 912 final records
  (`data_quality_flag` column).

## 7. Limitations of This Cleaning Process

- For conflicting duplicate `order_id` records, this process does not attempt to algorithmically
  decide which version is correct — that requires business/source-system context beyond this
  dataset.
- The 0%–25% "allowed discount range" is inferred from the data rather than a documented company
  policy; it should be validated against actual discounting policy.
- Calculation mismatches are flagged based on a >₹1 tolerance but the *root cause* (e.g. whether
  `sales` or `discount` is the corrupted field) is not determined — both are surfaced for analyst
  review rather than silently "fixed."
- `state`/`city` pairing was not cross-validated (e.g. checking a city actually belongs to its
  listed state), since no reference geography table was provided.
