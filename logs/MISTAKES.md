# Mistakes & Spaced Revision Log — T1

> **How to use:** Log every concept gap, wrong prediction, or bug here with a **Retest Date** (+3 days) so you actively revise it at the start of future sessions instead of forgetting it.

| Date | What Went Wrong / Concept Gap | Root Cause | Fix / Rule Learned | Retest Date | Concept Tag |
| :--- | :--- | :--- | :--- | :---: | :--- |
| 2026-12-03 | **Self-Test 1 (Join Fan-Out Prediction):** Order `#202` with 4 items and 3 split payments in a naive flat join. | Joining two child tables at different grains (`order_items` + `order_payments`) directly on `order_id` creates a Cartesian product (`4 × 3 = 12` rows). | Never flatten 2 multi-row child tables together. Aggregate `order_payments` to 1 row per `order_id` first (`stg_Payments_Agg`). On a naive `4 × 3` join: **`SUM(payment_value)` is inflated 4×** (repeated per item) and **`SUM(item_price)` is inflated 3×** (repeated per payment). | 2026-12-06 | Grain / Join Fan-Out |
| 2026-12-03 | **CSV Encoding Default (`1252` vs `65001`):** Excel preview defaulted to `1252: Western European (Windows)` on Olist CSVs. | Windows Excel guesses legacy encoding unless explicitly switched. | Always switch File Origin to **`65001: Unicode (UTF-8)`** in Power Query (and `Do not detect data types` on zip-code tables so `01310` isn't stripped to `1310`). | 2026-12-06 | Data Hygiene / Encoding |
| 2026-12-03 | **Multi-line CSV & UTF-8 BOM in Python:** Raw line count + `utf-8` fails/leaves `\ufeff` on Olist CSVs; `\"` broke in PowerShell 5.1. | Embedded newlines inside quoted review comments + BOM header in `product_category_name_translation.csv`. | Use `csv.reader(open(f, encoding='utf-8-sig'))` instead of raw line loops or plain `utf-8`. | 2026-12-06 | Python / CSV Parsing |
| 2026-12-03 | **Duplicate File Location (`logs\DECISIONS.md` vs `docs\DECISIONS.md`):** Created a second Decision Log inside `logs\`. | Pasted template into `logs\` instead of `docs\`. | Keep decisions strictly in `docs\DECISIONS.md`; keep `logs\` only for `AI_LOG.md`, `MISTAKES.md`, and `PREDICTIONS.md`. | 2026-12-06 | Repo Hygiene |
| 2026-12-04 | **Locked `$` Reference & Missing `ABS` in Reconciliation (`Checks!L4:L5`):** Dragging `=$K$4-$J$4` kept comparing Row 4 in Row 5 (`L5`), and `L6:L8` had hardcoded `0`s. | Clicked `K4`/`J4` directly from `GETPIVOTDATA` habit / copied absolute `$` locks instead of relative references (`=ABS(K4-J4)`). | Always write relative `=ABS(K4-J4)` before dragging down a check column, and attach Conditional Formatting (`> 0.01`) so hidden formula breaks are caught immediately. | 2026-12-07 | Excel Formulas / Audit Hygiene |
| 2026-12-05 | **Sheet Name Spacing & Empty Table `COUNTA` Quirk:** Created `Manual Order Adjustments` with spaces initially, and `COUNTA(tbl_ManualOrders[Record_ID])` showed `1` on a cleared table before formula switch/recalc. | VBA `Worksheets("Manual_Order_Adjustments")` requires exact underscores; Excel `COUNTA` can count a 0-row Table's placeholder cell as `1` after deleting table rows. | Match worksheet tab names character-for-character with VBA constants, delete test table rows via `Right-click -> Delete -> Table Rows`, and prefer `=COUNTIF(tbl_ManualOrders[Record_ID], "?*")` for counting real IDs. | 2026-12-08 | VBA / Structured Tables |

---

## Detailed Revision Notes

### 2026-12-03 — Self-Test 1: Grain & Join Fan-Out
- **Question:** If Order `#202` has **4 items** and **3 split payments**, how many rows will a naive flat join produce, and by what factor will `SUM(payment_value)` be inflated?
- **Answer:**
  - **Rows produced:** `4 × 3 = 12 rows` for that single order.
  - **Inflation on `SUM(payment_value)`:** Every payment slice is repeated once for each item, so `SUM(payment_value)` is inflated by **4×** (the number of items).
  - **Inflation on `SUM(item_price)`:** Every item is repeated once for each payment slice, so `SUM(item_price)` is inflated by **3×** (the number of payments).
