# Data Dictionary & Raw Data Quality Findings — Olist

> **Rule:** Raw CSVs in `data/raw/` are never modified. All fixes happen reproducibly in Power Query (Day 2).

## 1. Table Inventory & Grain

| File Name | Approx. Rows | Grain (1 Row = ...) | Primary / Candidate Key | Links To |
| :--- | :---: | :--- | :--- | :--- |
| `olist_orders_dataset.csv` | ~99,441 | 1 Customer Order | `order_id` | `customer_id` → Customers |
| `olist_order_items_dataset.csv` | ~112,650 | 1 Item Line in an Order | (`order_id`, `order_item_id`) | `order_id`, `product_id`, `seller_id` |
| `olist_order_payments_dataset.csv` | ~103,886 | 1 Payment Slice of an Order | (`order_id`, `payment_sequential`) | `order_id` → Orders |
| `olist_order_reviews_dataset.csv` | ~99,224 | 1 Review Survey Response | (`review_id`, `order_id`) *(Note: check duplicates!)* | `order_id` → Orders |
| `olist_customers_dataset.csv` | ~99,441 | 1 Order-Customer Mapping | `customer_id` *(note: `customer_unique_id` repeats!)* | Orders |
| `olist_products_dataset.csv` | ~32,951 | 1 Product SKU | `product_id` | Category translation |
| `olist_sellers_dataset.csv` | ~3,095 | 1 Marketplace Seller | `seller_id` | Order Items |
| `olist_geolocation_dataset.csv` | ~1,000,163 | 1 Lat/Lng Ping per Zip Prefix | *Many-to-one on `geolocation_zip_code_prefix`!* | Customers / Sellers |
| `product_category_name_translation.csv` | ~71 | 1 Category Translation | `product_category_name` | Products |

## 2. Real-World Data Traps Discovered on Day 1 (To Fix on Day 2)
1. **Fan-Out Risk (Orders ↔ Items ↔ Payments ↔ Reviews):** Never flatten all 4 into one sheet—aggregate Payments to Order grain (`total_payment_value`, `primary_payment_type`, `max_installments`) and deduplicate Reviews to 1 row per `order_id` before joining, or keep separate Fact/Dim tables in the Data Model.
2. **1M+ Row Geolocation Bomb:** `olist_geolocation_dataset.csv` has 1,000,163 rows with repeated zip prefixes. Must group by `geolocation_zip_code_prefix` (take mean/first Lat & Lng) in Power Query—never load raw 1M rows onto an Excel sheet.
3. **Leading-Zero Zip Codes:** Brazilian 5-digit `zip_code_prefix` values like `01310` must be forced to **Text** (`"01310"`), never Integer.
4. **Missing Delivery Timestamps:** `order_approved_at`, `order_delivered_carrier_date`, and `order_delivered_customer_date` contain nulls on canceled/in-transit orders. SLA metrics must filter cleanly to `order_status = "delivered"` AND non-null delivery dates.
5. **Portuguese Categories & Missing Translations:** `olist_products_dataset.csv` has null `product_category_name` (~610 products) AND ~2 Portuguese categories (e.g., `pc_gamer`, `portateis_cozinha_e_preparadores_de_alimentos`) missing from the translation CSV—handle with `COALESCE` / fallback `"Uncategorized"` or manual mapping in Power Query!
6. **Customer Identity Trap:** `customer_id` is unique *per order*; repeat buyer analysis requires `customer_unique_id`.