# FJ Shoes India — Shipment Cost Normalization Model
## Complete Analysis Pipeline

---

## Project Structure

```
fj_model/
│
├── data/
│   └── FJ_Assignment.xlsx          ← Raw parcel invoice data (214 rows)
│
├── scripts/
│   ├── charge_taxonomy_fn.py       ← Importable taxonomy classifier (core logic)
│   ├── 01_data_exploration.py      ← Load, explore, and flag data quality issues
│   ├── 02_charge_taxonomy.py       ← Taxonomy engine — classify every charge type
│   ├── 03_normalization_engine.py  ← Normalize to one row per shipment
│   ├── 04_carrier_analysis.py      ← Carrier / zone / service level benchmarks
│   ├── 05_worst_10pct.py           ← Identify worst 10%, concentration analysis
│   └── 06_build_excel.py           ← Build the 8-sheet Excel workbook
│
├── outputs/                        ← All generated files land here
│   ├── raw_with_taxonomy.csv
│   ├── normalized_shipments.csv
│   ├── excluded_charges.csv
│   ├── carrier_comparison.csv
│   ├── zone_analysis.csv
│   ├── service_level_analysis.csv
│   ├── worst_10pct_shipments.csv
│   ├── worst_10pct_concentration.csv
│   ├── normalized_with_anomaly_scores.csv
│   └── FJ_Shipment_Cost_Model.xlsx ← FINAL DELIVERABLE
│
├── run_all.py                      ← Master pipeline runner
└── README.md                       ← This file
```

---

## Quick Start

```bash
# 1. Install dependencies
pip install pandas openpyxl numpy xlsxwriter

# 2. Run full pipeline
python run_all.py

# 3. Open the result
outputs/FJ_Shipment_Cost_Model.xlsx
```

To run scripts individually:
```bash
python scripts/01_data_exploration.py
python scripts/02_charge_taxonomy.py
python scripts/03_normalization_engine.py
python scripts/04_carrier_analysis.py
python scripts/05_worst_10pct.py
python scripts/06_build_excel.py
```

---

## Problem Statement

FJ Shoes ships 4-lb parcels all over India via 9 carriers (Delhivery, DTDC,
Blue Dart, FedEx, Gati, Ekart Logistics, DHL, Ecom Express, Safe Express).

The raw invoice file has 214 charge-line rows in long format — one row per
charge type per shipment. The task is to:

1. Design a normalized cost model that enables fair carrier comparison
2. Define which charges to include or exclude, and why
3. Quantify how normalization changes carrier-level rankings
4. Identify the worst 10% of shipments by cost and analyse their patterns

---

## Charge Taxonomy — The Core Framework

Every charge type is mapped to one of four categories:

| Category   | Decision        | Rationale |
|------------|-----------------|-----------|
| BASE       | ✅ INCLUDE       | Core freight charge — the fundamental per-shipment cost |
| SURCHARGE  | ✅ INCLUDE       | Structural, recurring, unavoidable: fuel, tax, DAS, demand pricing |
| PENALTY    | ⚠ INCLUDE*      | Avoidable charges — included but broken out for accountability |
| EXCLUDED   | ❌ EXCLUDE       | Billing artifacts, foreign taxes, template rows — not actual costs |

### What is EXCLUDED and why

| Charge Family                  | Count | Reason |
|-------------------------------|-------|--------|
| Future Day Pickup (108 variants) | 108 | Carrier tariff catalog templates — not actual charges |
| Billing Adjustment (weekly)    | 23   | Periodic reconciliation artifacts — not per-shipment |
| Adjustment (generic)           | 5    | Net billing corrections — would distort gross cost |
| Foreign taxes (GST, PST, etc.) | 12   | International charges — irrelevant to US domestic |
| Declared Value / Insurance     | 2    | Shipper opt-in — not a standard cost |

**Total excluded: 168/214 rows (78.5%)**

---

## Normalization Formula

```
Normalized_Cost(shipment) = Σ BASE charges
                           + Σ SURCHARGE charges
                           + Σ PENALTY charges
```

All charge lines for a tracking number are summed after taxonomy filtering.

---

## Key Results

### Carrier Rankings (Normalized Cost)

| Rank | Carrier         | Avg Norm Cost ($) | Avg Raw Cost ($) | Rank Shift |
|------|-----------------|-------------------|------------------|------------|
| 1    | FedEx           | 17.19             | 23.44            | → 0        |
| 2    | DTDC            | 19.04             | 29.75            | → 0        |
| 3    | Ecom Express    | 19.45             | 50.45            | ↑ 3        |
| 4    | DHL             | 20.30             | 51.30            | ↑ 3        |
| 5    | Gati            | 20.44             | 52.94            | ↑ 3        |
| 6    | Ekart Logistics | 21.00             | 33.50            | ↓ 3        |
| 7    | Blue Dart       | 21.44             | 41.44            | ↓ 2        |
| 8    | Delhivery       | 21.56             | 37.81            | ↓ 4        |
| 9    | Safe Express    | 28.08             | 78.08            | → 0        |

### Worst 10% Analysis (Bonus)

- **Threshold**: $30.00 (90th percentile)
- **Count**: 6 shipments
- **Their spend**: $187.00 = **19.7% of total normalized spend**
- **Concentrated in**: Express and Economy service levels
- **Primary driver**: Penalty charges (address correction, weight overages, signature fees)

---

## Data Quality Issues Found

| ID    | Severity | Issue                              | Action |
|-------|----------|------------------------------------|--------|
| DQ-01 | HIGH     | Zone format inconsistency          | Normalized via regex |
| DQ-02 | MEDIUM   | Non-4-lb weights (spec says 4 lbs) | Retained, flagged |
| DQ-03 | HIGH     | Future dates (2028–2032)           | All excluded rows — no impact |
| DQ-04 | HIGH     | Duplicate tracking numbers         | Expected long-format — handled by groupby |
| DQ-05 | LOW      | Weight charge name variants        | Unified via substring matching |
| DQ-06 | MEDIUM   | International charges in India data| All excluded |
| DQ-07 | MEDIUM   | Missing base freight line (44/46)  | Dataset is surcharge-only extract |

---

## Assumptions

| ID  | Assumption |
|-----|-----------|
| A1  | All shipments are 4 lbs per spec; non-4-lb rows flagged but retained |
| A2  | Two zone formats normalized to integer |
| A3  | Future dates are template rows — excluded |
| A4  | Billing Adjustments are reconciliation artifacts — excluded |
| A5  | Future Day Pickup rows are tariff templates — excluded |
| A6  | Generic Adjustment rows are net corrections — excluded |
| A7  | Foreign taxes are irrelevant to US domestic context — excluded |
| A8  | Penalty charges are actual cash paid — included but flagged |
| A9  | Dataset is long-format (one charge per row) — aggregated by tracking number |
| A10 | All charges are in USD ($) — no currency column present |

---

## Excel Workbook — Sheet Guide

| Sheet | Contents |
|-------|----------|
| 1. Executive Summary     | KPI tiles, carrier benchmark table, charge classification summary, 5 key findings |
| 2. Raw Data & Audit      | All 214 rows colour-coded: green=BASE, blue=SURCHARGE, amber=PENALTY, purple=EXCLUDED |
| 3. Charge Taxonomy       | Every unique charge type with category, decision, rationale, count, total |
| 4. Normalized Shipments  | 46 shipments with Base/Surcharge/Penalty breakdown; heat-map; worst-10% highlighted in red |
| 5. Carrier Analysis      | Carrier, zone, and service-level benchmarks side by side |
| 6. Worst 10% Analysis    | 6 outlier shipments, concentration tables, spend contribution |
| 7. Assumptions & Method  | 7-step methodology, 10 documented assumptions with edge cases |
| 8. Data Quality Report   | 7 DQ issues with severity (HIGH/MEDIUM/LOW) and handling decisions |

---

## Dependencies

```
pandas>=1.5
openpyxl>=3.0
numpy>=1.21
```

Install: `pip install pandas openpyxl numpy`
