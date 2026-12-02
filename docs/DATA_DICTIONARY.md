# Data Dictionary & Raw Data Quality Findings — Olist

> **Rule:** Raw CSVs in `data/raw/` remain read-only. All cleaning, deduplication, and type normalization happen reproducibly in Power Query (M).

## 1. Table Inventory & Grain

| File Name | Exact Rows | Grain (1 Row = ...) | Primary / Candidate Key | Links To |
| :--- | :---: | :--- | :--- | :--- |
| `olist_orders_dataset.csv` | 99,441 | 1 Customer Order | `order_id` | `customer_id` → Customers |
| `olist_order_items_dataset.csv` | 112,650 | 1 Item Line in an Order | (`order_id`, `order_item_id`) | `order_id`, `product_id`, `seller_id` |
| `olist_order_payments_dataset.csv` | 103,886 | 1 Payment Slice of an Order | (`order_id`, `payment_sequential`) | `order_id` → Orders |
| `olist_order_reviews_dataset.csv` | 99,224 *(98,673 unique `order_id`s)* | 1 Review Survey Response | `review_id` *(551 duplicate `order_id` rows!)* | `order_id` → Orders |
| `olist_customers_dataset.csv` | 99,441 | 1 Order-Customer Mapping | `customer_id` *(note: `customer_unique_id` repeats!)* | Orders |
| `olist_products_dataset.csv` | 32,951 | 1 Product SKU | `product_id` | Category translation |
| `olist_sellers_dataset.csv` | 3,095 | 1 Marketplace Seller | `seller_id` | Order Items |
| `olist_geolocation_dataset.csv` | 1,000,163 | 1 Lat/Lng Ping per Zip Prefix | *Many-to-one on `geolocation_zip_code_prefix`!* | Customers / Sellers |
| `product_category_name_translation.csv` | 71 | 1 Category Translation | `product_category_name` | Products |

## 2. Real-World Data Traps & Power Query Transformations Applied
1. **Fan-Out Prevention (Orders <-> Items <-> Payments <-> Reviews):** Avoided flattening all 4 tables into one sheet—aggregated Payments to Order grain (`total_payment_value`, `primary_payment_type`, `max_installments`), deduplicated Reviews to 1 row per `order_id`, and kept `Fact_Orders` and `Fact_Order_Items` separate in the Data Model.
2. **1M+ Row Geolocation Compression:** `olist_geolocation_dataset.csv` contains 1,000,163 rows with repeated zip prefixes. Grouped by `geolocation_zip_code_prefix` (mean Lat/Lng centroids) in Power Query so raw 1M+ rows never load onto a worksheet.
3. **Leading-Zero Zip Codes:** Forced Brazilian 5-digit `zip_code_prefix` fields (e.g., `"01310"`) to **Text** (`Text.PadStart(..., 5, "0")`) with automatic type detection disabled.
4. **Missing Delivery Timestamps:** `order_approved_at`, `order_delivered_carrier_date`, and `order_delivered_customer_date` contain nulls (**2,965** missing `order_delivered_customer_date` rows verified) on canceled/invoiced/in-transit orders. SLA metrics filter cleanly to `order_status = "delivered"` with non-null delivery dates.
5. **Portuguese Categories & Missing Translations:** `olist_products_dataset.csv` has ~610 null `product_category_name` rows plus untranslated categories (e.g., `pc_gamer`, `portateis_cozinha_e_preparadores_de_alimentos`); mapped cleanly via fallback `"Uncategorized"` / manual dictionary rules in Power Query.
6. **Customer Identity Grain:** `customer_id` is unique *per order*; repeat buyer analysis uses `customer_unique_id`.
7. **Encoding & Multi-Line CSV Handling:**
   - Configured Power Query CSV sources to **`65001: Unicode (UTF-8)`** (preventing `1252` Windows accent corruption on Portuguese text such as `São Paulo`, `Não`, `Péssimo`).
   - `product_category_name_translation.csv` contains a UTF-8 BOM (`\ufeff`); Python audit scripts use `encoding='utf-8-sig'`.
   - `olist_order_reviews_dataset.csv` contains multi-line quoted comments; Python validation parses with `csv.reader` rather than raw line counting.

## 3. Loaded Star Schema & Analytics Tables
1. **Staging Queries (Connection Only):** `stg_Payments_Agg` (order-grain payment totals, `primary_payment_type`), `stg_Reviews_Dedup` (deduplicated to 1 review per `order_id`), `stg_Geolocation` (compressed from 1,000,163 rows to unique 5-digit text `Zip_5` centroids).
2. **Power Pivot Star Schema (Data Model):**
   - `Dim_Date` (date key column: `Dim_Date[Date]`, plus `Year`, `YearMonth`, `Weekday_Name`, `Weekday_Num`) — Active relationship to `Fact_Orders[Purchase_Date]`, Inactive relationship to `Fact_Orders[Delivered_Date]` (`USERELATIONSHIP`).
   - `Dim_Customers` (`99,441` rows, `customer_state`), `Dim_Products` (`32,951` SKUs, `Category_English`, `Weight_Tier`), `Dim_Sellers` (`3,095` sellers, `seller_state`).
   - `Fact_Orders` (`99,441` rows at 1-order grain) and `Fact_Order_Items` (`112,650` rows at 1-item-line grain).
3. **Statistical Extract & Pivot Engine (`Analysis_Stats`):**
   - `Data_Stats_Extract` (`tbl_Orders_Stats`, `A1:E96479`, `96,478` delivered orders exported cleanly from Data Model for Chi-Square, Welch's t-test, Solver `COUNTIFS`, and `RANDARRAY` Monte Carlo).
   - `Stats_Pivots` (`PT0`-`PT10` feeding KPI cards, dynamic insight titles, and all SaaS dashboard charts across `Exec_Overview`, `SLA_Control_Tower`, and `Unit_Economics_Pareto`).