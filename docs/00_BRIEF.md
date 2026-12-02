# 00_BRIEF — Olist Marketplace Operations, SLA & Unit-Economics War-Room

## 1. The Vague Stakeholder Ask
"Delivery complaints and 1–2 star reviews are hurting us, shipping costs look too high on cheap items, and ops needs a reliable Excel system to track performance and log manual order/incident adjustments."

## 2. Clarifying Questions an Analyst Must Ask Before Touching Data
1. **What defines a 'late' delivery?** Is SLA measured against `order_estimated_delivery_date` (what we promised the customer) or against carrier handoff?
2. **What is our unit of revenue and shipping?** Does `price` exclude `freight_value`, and who absorbs high freight-to-price ratios (customer, seller, or platform subsidy)?
3. **Which order statuses count in KPIs?** Should `canceled` and `unavailable` orders be excluded from GMV/delivery SLA, or tracked separately as cancellation loss?
4. **Who owns the decision?** Operations Head (SLA promises & seller penalties) and Category Manager (pricing/freight thresholds).

## 3. Question Tree (Big Question → Sub-Questions → Metrics)
- **Big Decision:** How do we reduce bad reviews caused by late deliveries while protecting item-level margin from excessive freight costs?
  - **Sub-Q1 (SLA Impact):** How strongly do late deliveries (`actual > estimated`) increase 1–2 star reviews?
    - *Metrics:* Late Delivery Rate %, SLA Breach Days (`Delivered - Estimated`), Bad Review Rate % (`1–2 stars`).
  - **Sub-Q2 (Logistics Bottlenecks):** Which seller states, customer states, and shipping lanes drive the worst delays?
    - *Metrics:* Pareto % of late orders by State/Seller, P50 vs. P90 Delivery Days.
  - **Sub-Q3 (Unit Economics):** Which product categories have unsustainable `freight_value / price` ratios?
    - *Metrics:* Gross Merchandise Value (GMV = `SUM(price)`), Total Freight, Freight-to-Price %, Net Item Value (`price - freight_value` proxy where subsidized).
  - **Sub-Q4 (Operational Entry):** How do ops staff safely log new/adjusted order records without breaking formulas?
    - *Mechanism:* Protected Input Form + VBA validation + Audit Log + 1-click Refresh & PDF Pack.

## 4. Decision Owner & Actionability
- **Owners:** Marketplace Operations Lead & Logistics Team.
- **Actions This Will Trigger:**
  - Tighten or adjust estimated delivery buffer days on chronic late lanes (`Solver` optimization on Day 4).
  - Flag/coach top 20% worst-performing sellers/lanes causing 80% of SLA breaches.
  - Set minimum basket or freight-sharing rules on categories where freight exceeds X% of item price.

## 5. Success Metrics & Guardrails
- **Primary Metrics:** Late Delivery Rate %, Bad Review Rate % (1–2★), Total GMV, Freight-to-Price %.
- **Guardrail Metric:** Adding buffer days to promises cannot push promised wait times so high that conversion/customer satisfaction drops unreasonably (modeled in Day 4 trade-off).

## 6. Scope
- **In Scope:** Delivered, shipped, and canceled Olist orders (2016–2018); item, payment, seller, product, and review tables; automated VBA order/adjustment entry form; statistical hypothesis proof; Solver buffer model; 3-page dashboard.
- **Out of Scope:** NLP sentiment modeling on Portuguese review text (belongs in Python projects); real-time API streaming; true seller COGS (Olist gives item price and freight, not wholesale cost—we will document this limitation honestly!).

## 7. Data Sources & Governance
- **Source:** Brazilian E-Commerce Public Dataset by Olist (`olistbr/brazilian-ecommerce` on Kaggle, CC BY-NC-SA 4.0).
- **Privacy:** Customer/seller IDs are anonymized hashes; review comments have real company names masked by Olist. No real PII collected.