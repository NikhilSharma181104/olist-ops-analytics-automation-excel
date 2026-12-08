# Olist Marketplace Operations, SLA & Unit-Economics War-Room

> **End-to-end Excel operations analytics and automation system** built on **real, uncleaned public e-commerce data** (99,441 orders across 9 relational CSVs).  
> Combines **Power Query (M) ETL**, **Power Pivot Star Schema & DAX**, **Production VBA Automation**, **Hypothesis Testing (Chi-Square & Welch's t-test)**, **Excel Solver + 1,000-Trial Monte Carlo**, and a **3-Page SaaS-Style Executive Cockpit**.

---

## 1. Executive Outcome (At a Glance)

| Metric / Finding | Verified Result | Operational Implication |
| :--- | :--- | :--- |
| **Marketplace Scale (`2016–2018`)** | **99,441 Orders** \| **112,650 Items** \| **13.59M BRL GMV** | Reconciled to **0.00 variance** against Python CSV ground truth (`Checks`). |
| **Late Delivery Impact (`H1`)** | **62.4%** bad reviews (1-2 star) when late vs. **9.3%** on time (**+53.1 pp lift**, `p < 0.001`) | 1-2 star orders average **+9.13 extra delivery days** (`20.15d` vs. `11.02d`, Welch `t = 64.41`, `p < 0.001`). |
| **Geographic Concentration (`H2`)** | Top **6 customer states** (`SP, RJ, MG, BA, RS, SC`) drive **74.2%** of all `6,534` late orders | Long-haul corridors from `SP` dominate delays (`SP -> RJ`: `1,269` late items at `13.5%`; `SP -> MA`: `19.7%`). |
| **Freight-to-Price Drag (`H3`)** | **5.8 pp** weight-tier gap (**20.2%** Light `<500g` vs. **14.4%** Heavy `2-10kg`) | `Office Furniture` (**25.0%**) and `Telephony` (**22.0%**, **65.1%** of items >=30% drag) lead margin erosion. |
| **Buffer Optimization (`H4` — Rejected)** | Solver optimal buffer = **`+0 days`** (**228,690 BRL** min cost; **0.0%** MC win rate) | Honest kill criterion triggered: blanket buffers add net wait cost; target chronic lanes & high-risk sellers instead. |

---

## 2. Dashboard, Form & Statistical Engine Previews

### Executive Overview (`Exec_Overview`)
*Top-line KPIs (`99,441` orders, `13.59M BRL` GMV, `16.6%` freight drag, `6.8%` late rate, `14.7%` bad reviews), monthly trend sparklines, payment mix, and synced cross-page Slicers/Timeline.*

![Executive Overview](outcomes/01_exec_overview.png)

### Logistics & SLA Control Tower (`SLA_Control_Tower`)
*Statistical proof (`H1` lift), Top-6 customer state Pareto (`74.2%`), Brazil regional delay map, Top 10 bottleneck lanes, and Solver cost curve (`0–7` buffer days).*

![SLA Control Tower](outcomes/02_sla_control_tower.png)

### Unit Economics & Seller Pareto (`Unit_Economics_Pareto`)
*Category freight-to-price drag vs. 30% threshold, weight-tier comparison (`H3`), conditional-formatted Top 15 high-risk sellers action table, and seller playbook.*

![Unit Economics and Seller Pareto](outcomes/03_unit_economics.png)

### Protected Ops Entry Form & Statistical / Solver Workbench
| Automated Order Entry Form (`Order_Entry_Form`) | Statistical Tests & Solver (`Analysis_Stats`) |
| :---: | :---: |
| ![Order Entry Form](outcomes/04_order_entry_form.png) | ![Stats and Solver](outcomes/05_stats_solver.png) |

---

## 3. Business Question & Decision Supported

**Stakeholder Ask:** Why are 1-2 star customer reviews concentrated in specific segments, which shipping lanes and product categories leak unit value through excessive freight, and how can operations staff safely log manual order/SLA adjustments without breaking workbook formulas?

- Full framing, question tree, and scope: [`docs/00_BRIEF.md`](docs/00_BRIEF.md)
- Data grain, keys, and cleaning rules: [`docs/DATA_DICTIONARY.md`](docs/DATA_DICTIONARY.md)
- Architecture, DAX, VBA, and Solver trade-offs: [`docs/DECISIONS.md`](docs/DECISIONS.md)

---

## 4. Data Source & Real-World Engineering Challenges Solved

- **Dataset:** [Brazilian E-Commerce Public Dataset by Olist](https://www.kaggle.com/datasets/olistbr/brazilian-ecommerce) (Kaggle, Licence: **CC BY-NC-SA 4.0**).
- **Scale:** 9 relational CSVs (`99,441` orders, `112,650` order items, `103,886` payments, `99,224` reviews with `98,673` unique `order_id`s, `32,951` products, `3,095` sellers, `1,000,163` geolocation pings).
- **Data Quality Traps Resolved in Power Query (M) & Star Schema:**
  1. **Join Fan-Out Elimination:** Pre-aggregated split payments (`stg_Payments_Agg`) and deduplicated multi-survey reviews (`stg_Reviews_Dedup`) to 1-row-per-order grain; separated `Fact_Orders` (`99,441` rows) from `Fact_Order_Items` (`112,650` rows).
  2. **1M+ Geolocation Compression:** Grouped `1,000,163` raw lat/lng pings down to unique 5-digit text `Zip_5` centroids (`Text.PadStart`), preserving leading zeros (`"01310"`) via `Do not detect data types`.
  3. **Encoding & Role-Playing Dates:** Enforced `65001: Unicode (UTF-8)` for Portuguese accents, handled missing delivery timestamps cleanly on canceled/unavailable orders, and implemented `USERELATIONSHIP` on `Dim_Date[Date]` for Purchase vs. Delivered date measures.

---

## 5. System Architecture

```mermaid
flowchart LR
    A["9 Raw Olist CSVs<br/>(data/raw - Read Only)"] --> B["Power Query (M) ETL<br/>Parameterized Path + Dedup + Clean"]
    B --> C["Power Pivot Star Schema & DAX<br/>(Zero Fan-Out)"]
    C --> D["Reconciliation Audit<br/>(Python Ground Truth = 0.00 Diff)"]
    C --> E["Analysis_Stats<br/>Chi-Square, Welch t-Test, Solver, Monte Carlo"]
    F["Order_Entry_Form<br/>(Protected + Validation)"] -->|ListObject VBA| G["tbl_ManualOrders + Audit_Log"]
    C --> H["3-Page SaaS Dashboard<br/>(Synced Slicers + Locked Icons)"]
    E --> H
    H -->|1-Click VBA Export| I["ExportDashboardPDF<br/>(Landscape 5-Page Report Pack)"]
```

---

## 6. Statistical Hypotheses & Verified Verdicts

Full pre-registered criteria and test details: [`docs/HYPOTHESES.md`](docs/HYPOTHESES.md)

| ID | Hypothesis | Method | Verified Evidence | Verdict |
| :---: | :--- | :--- | :--- | :---: |
| **H1** | Late deliveries (`actual > estimated`) drive higher 1-2 star bad reviews and longer average wait | Chi-Square (`n = 95,824`) + Welch's t-test (`n = 12,268` vs `75,639`) | Bad reviews jump from **9.3%** on time to **62.4%** when late (**+53.1 pp**, `p < 0.001`); 1-2 star orders average **20.15d** vs **11.02d** (**+9.13d**, `t = 64.41`, `df = 13,161.77`, `p < 0.001`). | **Supported** |
| **H2** | <=20% of customer states account for >=50% of all late deliveries | Pareto 80/20 across 27 states (`n = 6,534` delivered late orders) & lanes | Top 6 states (`SP, RJ, MG, BA, RS, SC`) drive **74.2%** of late orders (Top 5 = **69.7%**); top late lanes are `SP -> SP` (`1,615`), `SP -> RJ` (`1,269`, `13.5%`), and `SP -> MG` (`426`). | **Supported** |
| **H3** | Low-ticket/bulky items suffer disproportionately higher freight-to-price drag (`>=5 pp` tier gap) | Weight-tier & Top-20 GMV category DAX (`M84 = 0.00` diff vs `Checks`) | **5.8 pp** weight-tier spread (`Light <500g` **20.2%** on `75.36 BRL` avg vs `Heavy 2-10kg` **14.4%** on `181.11 BRL` avg); `Office Furniture` hits **25.0%** and **65.1%** of `Telephony` items exceed 30% freight drag. | **Supported** |
| **H4** | Adding a `+2 to +4d` promise buffer minimizes combined penalty + wait cost | Integer Solver (`0-7d`) + 1,000-trial `RANDARRAY` Monte Carlo | Under modeled weights (`35 BRL/late`, `0.65 BRL/d` wait across `96,470` orders), **`+0d`** gives the lowest cost (**228,690 BRL**; `+1d` = `262,521 BRL`), with **0.0%** Monte Carlo win rate (`Mean = 0 BRL`). | **Rejected** |

---

## 7. Production VBA Modules (Readable on GitHub)

Unlike binary `.xlsm` files, all VBA modules are exported in [`vba/`](vba/) for direct code review:
- [`vba/modOrderEntry.bas`](vba/modOrderEntry.bas) — `Option Explicit`, named-range input validation (`inp_*`), `Application.Match` duplicate guard, clipboard-free `ListObject.ListRows.Add` append into `tbl_ManualOrders`, form reset, and `On Error GoTo CleanFail` cleanup.
- [`vba/modRefreshAndExport.bas`](vba/modRefreshAndExport.bas) — Synchronous Power Query/Pivot `RefreshAllAnalytics` timer (`out_LastRefresh`) and 1-click landscape `ExportDashboardPDF` with explicit `PrintArea` bounds across all 5 front-end sheets.
- [`vba/modSheetGuards.bas`](vba/modSheetGuards.bas) — Centralized `UserInterfaceOnly` sheet protection (`UnprotectSheetSafe`, `ProtectSheetSafe`) and structured `Audit_Log` writer (`WriteAuditLog`).

---

## 8. How to Reproduce (5 Steps)

1. Clone this repository:
   ```powershell
   git clone https://github.com/NikhilSharma181104/olist-ops-analytics-automation-excel.git
   ```
2. Download the 9 Olist CSV files from [Kaggle](https://www.kaggle.com/datasets/olistbr/brazilian-ecommerce) and extract them into `data/raw/` (excluded from Git via `.gitignore`).
3. Open `Olist_Operations_WarRoom.xlsm` in Microsoft Excel (Office 2021+) and click **Enable Content** to enable Power Pivot and VBA macros.
4. Update Power Query parameter `pRawFolderPath` (**Data -> Get Data -> Launch Power Query Editor -> pRawFolderPath**) to your local `data\raw` path, then click **Refresh All Data** on `Order_Entry_Form`.
5. Test adding an adjustment row on `Order_Entry_Form` (inspect `Manual_Order_Adjustments` and `Audit_Log`), or click **Export PDF Pack** to generate a timestamped 5-page PDF inside `outcomes/`. *(Sheet unprotect password for maintenance: `OlistOps2026`.)*

---

## 9. Limitations, Governance & Tooling Notes

- **Analytical Limitations:** Olist reports item `price` and `freight_value` without seller wholesale COGS, so unit economics evaluates freight-to-price margin drag rather than gross product margin. Solver penalty (`35 BRL/late`) and wait-drag (`0.65 BRL/day`) weights are explicitly modeled operational assumptions requiring a controlled regional A/B test to validate conversion elasticity. Dataset spans historical `2016–2018` transactions.
- **Privacy & Governance:** Customer and seller identifiers are anonymized Olist hashes; no personal PII is included.
- **Engineering & Tooling Note:** AI coding assistants were used to accelerate VBA boilerplate scaffolding and documentation formatting; all Power Query ETL logic, Star Schema grain design, DAX measures, statistical formulas, Python raw-CSV reconciliations (`0.00` variance), and dashboard validations were engineered and verified manually (see [`logs/RECONCILIATION_AND_QA_LOG.md`](logs/RECONCILIATION_AND_QA_LOG.md) and [`logs/DATA_TRAPS.md`](logs/DATA_TRAPS.md)).

---

## 10. Repository Map

- [`Olist_Operations_WarRoom.xlsm`](Olist_Operations_WarRoom.xlsm) — Macro-enabled Power Pivot, Solver & VBA workbook
- [`docs/`](docs/) — Business brief, hypothesis register, data dictionary, decision log, and SVG navigation icons (`docs/icons/`)
- [`vba/`](vba/) — Exported `.bas` VBA modules for browser code inspection
- [`outcomes/`](outcomes/) — High-resolution dashboard, form, and stats/Solver screenshots
- [`logs/`](logs/) — Independent reconciliation & QA log (`RECONCILIATION_AND_QA_LOG.md`) and engineering data-trap post-mortems (`DATA_TRAPS.md`)
