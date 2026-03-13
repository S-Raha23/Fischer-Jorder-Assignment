"""
=============================================================================
SCRIPT 03 — NORMALIZATION ENGINE
=============================================================================
Purpose : Apply the charge taxonomy to the raw data, clean zone/weight fields,
          aggregate to one row per shipment, and produce the canonical
          "normalized shipment table" used by all downstream analysis.

Input   : data/FJ_Assignment.xlsx
Output  : outputs/normalized_shipments.csv
          outputs/excluded_charges.csv
          outputs/raw_with_taxonomy.csv

Run     : python scripts/03_normalization_engine.py
=============================================================================
"""

import pandas as pd
import numpy as np
from pathlib import Path
import sys

# Import taxonomy from sibling script
sys.path.insert(0, str(Path(__file__).resolve().parent))
from charge_taxonomy_fn import classify_charge

BASE_DIR   = Path(__file__).resolve().parent.parent
DATA_FILE  = BASE_DIR / "data" / "FJ_Assignment.xlsx"
OUT_DIR    = BASE_DIR / "outputs"
OUT_DIR.mkdir(exist_ok=True)


# =============================================================================
# 1. LOAD & CLEAN RAW DATA
# =============================================================================
print("=" * 70)
print("STEP 1 — LOAD & CLEAN RAW DATA")
print("=" * 70)

df = pd.read_excel(DATA_FILE, sheet_name="FJ Assignment - Sheet1")
print(f"  Raw rows: {len(df)}")

# ── Zone normalization ──────────────────────────────────────────────────────
# Two formats: "Zone 6" (text, rows 0-19) vs bare integer "3" (rows 20+)
# Decision: strip prefix, cast to int
df["Zone_Clean"] = (
    df["Zones"]
    .astype(str)
    .str.replace("Zone ", "", regex=False)
    .str.strip()
)
df["Zone_Clean"] = pd.to_numeric(df["Zone_Clean"], errors="coerce").astype("Int64")

# ── Weight normalization ────────────────────────────────────────────────────
# Two formats: "4 lbs" (string) vs 4 (integer)
df["Weight_Clean"] = (
    df["Weight (lbs)"]
    .astype(str)
    .str.replace(" lbs", "", regex=False)
    .str.strip()
)
df["Weight_Clean"] = pd.to_numeric(df["Weight_Clean"], errors="coerce")

# ── Data quality flags ──────────────────────────────────────────────────────
df["flag_non4lb"]     = df["Weight_Clean"] != 4
df["flag_zone_text"]  = df["Zones"].astype(str).str.startswith("Zone ")
df["flag_future_date"]= df["Date of Delivery"] > pd.Timestamp("2025-06-30")

print(f"  Non-4-lb rows     : {df['flag_non4lb'].sum()}")
print(f"  Zone-text rows    : {df['flag_zone_text'].sum()}")
print(f"  Future-date rows  : {df['flag_future_date'].sum()}")


# =============================================================================
# 2. APPLY CHARGE TAXONOMY
# =============================================================================
print("\n" + "=" * 70)
print("STEP 2 — APPLY CHARGE TAXONOMY")
print("=" * 70)

df[["Charge_Category", "Classification_Reason"]] = df["Charge Type"].apply(
    lambda x: pd.Series(classify_charge(x))
)

cat_summary = (
    df.groupby("Charge_Category")
    .agg(rows=("Charge", "count"), total=("Charge", "sum"),
         unique_types=("Charge Type", "nunique"))
    .reset_index()
)
print("\n  Category distribution:")
print(cat_summary.to_string(index=False))

# Split into included vs excluded
included = df[df["Charge_Category"].isin(["BASE", "SURCHARGE", "PENALTY"])].copy()
excluded = df[df["Charge_Category"] == "EXCLUDED"].copy()
print(f"\n  Included rows : {len(included)}")
print(f"  Excluded rows : {len(excluded)}")


# =============================================================================
# 3. AGGREGATE TO SHIPMENT LEVEL
# =============================================================================
print("\n" + "=" * 70)
print("STEP 3 — AGGREGATE TO ONE ROW PER SHIPMENT")
print("=" * 70)

# Groupby keys: all non-charge shipment attributes
GROUP_KEYS = [
    "Tracking Number", "Carrier Name", "Service Level",
    "Zone_Clean", "Weight_Clean", "Dimensions (in)",
    "Pickup Zipcode", "Dropoff Zipcode", "Date of Delivery",
]

# ── Normalized cost = sum of all included charges per shipment ──────────────
normalized = (
    included.groupby(GROUP_KEYS)["Charge"]
    .sum()
    .reset_index()
    .rename(columns={"Charge": "Normalized_Cost"})
)

# ── Cost breakdown by category ──────────────────────────────────────────────
def cost_by_cat(cat):
    return (
        included[included["Charge_Category"] == cat]
        .groupby("Tracking Number")["Charge"]
        .sum()
        .rename(f"{cat}_Cost")
    )

base_cost    = cost_by_cat("BASE")
surch_cost   = cost_by_cat("SURCHARGE")
penalty_cost = cost_by_cat("PENALTY")

# ── Extra metadata per shipment ─────────────────────────────────────────────
excluded_amt = (
    excluded.groupby("Tracking Number")["Charge"]
    .sum()
    .rename("Excluded_Amount")
)
raw_total = (
    df.groupby("Tracking Number")["Charge"]
    .sum()
    .rename("Raw_Total_Cost")
)
charge_line_count = (
    df.groupby("Tracking Number")["Charge Type"]
    .nunique()
    .rename("Num_Charge_Types")
)
penalty_types_list = (
    included[included["Charge_Category"] == "PENALTY"]
    .groupby("Tracking Number")["Charge Type"]
    .apply(lambda x: "; ".join(sorted(set(x))))
    .rename("Penalty_Types")
)
has_base = (
    included[included["Charge_Category"] == "BASE"]
    .groupby("Tracking Number")["Charge"]
    .count()
    .gt(0)
    .rename("Has_Base_Charge")
)

# ── Merge everything onto normalized table ──────────────────────────────────
for series in [base_cost, surch_cost, penalty_cost, excluded_amt,
               raw_total, charge_line_count, penalty_types_list, has_base]:
    normalized = normalized.merge(
        series, left_on="Tracking Number", right_index=True, how="left"
    )

# Fill nulls
for col in ["BASE_Cost", "SURCHARGE_Cost", "PENALTY_Cost",
            "Excluded_Amount", "Has_Base_Charge"]:
    normalized[col] = normalized[col].fillna(0)

normalized["Has_Base_Charge"] = normalized["Has_Base_Charge"].astype(bool)

# ── Derived metrics ─────────────────────────────────────────────────────────
normalized["Normalization_Delta"] = (
    normalized["Normalized_Cost"] - normalized["Raw_Total_Cost"]
)
normalized["Surcharge_Pct"] = np.where(
    normalized["Normalized_Cost"] > 0,
    normalized["SURCHARGE_Cost"] / normalized["Normalized_Cost"] * 100,
    0,
)
normalized["Penalty_Pct"] = np.where(
    normalized["Normalized_Cost"] > 0,
    normalized["PENALTY_Cost"] / normalized["Normalized_Cost"] * 100,
    0,
)
normalized["Has_Penalty"] = normalized["PENALTY_Cost"] > 0

# ── 90th-percentile worst-10% flag ─────────────────────────────────────────
p90 = normalized["Normalized_Cost"].quantile(0.90)
normalized["Is_Worst_10pct"] = normalized["Normalized_Cost"] >= p90
normalized["Cost_Percentile"] = normalized["Normalized_Cost"].rank(pct=True) * 100

# Rename for clarity
normalized = normalized.rename(columns={
    "Tracking Number": "Tracking_Number",
    "Carrier Name":    "Carrier",
    "Service Level":   "Service_Level",
    "Zone_Clean":      "Zone",
    "Weight_Clean":    "Weight_lbs",
    "Dimensions (in)": "Dimensions",
    "Pickup Zipcode":  "Pickup_Zip",
    "Dropoff Zipcode": "Dropoff_Zip",
    "Date of Delivery":"Delivery_Date",
    "BASE_Cost":       "Base_Cost",
    "SURCHARGE_Cost":  "Surcharge_Cost",
    "PENALTY_Cost":    "Penalty_Cost",
})

normalized = normalized.sort_values("Normalized_Cost", ascending=False).reset_index(drop=True)

print(f"\n  Normalized shipment rows: {len(normalized)}")
print("\n  Summary stats:")
print(normalized[["Normalized_Cost","Base_Cost","Surcharge_Cost","Penalty_Cost"]].describe().to_string())


# =============================================================================
# 4. SAVE OUTPUTS
# =============================================================================
print("\n" + "=" * 70)
print("STEP 4 — SAVE OUTPUTS")
print("=" * 70)

norm_path    = OUT_DIR / "normalized_shipments.csv"
excl_path    = OUT_DIR / "excluded_charges.csv"
raw_tax_path = OUT_DIR / "raw_with_taxonomy.csv"

normalized.to_csv(norm_path, index=False)
excluded.to_csv(excl_path, index=False)
df.to_csv(raw_tax_path, index=False)

print(f"  Saved: {norm_path}")
print(f"  Saved: {excl_path}")
print(f"  Saved: {raw_tax_path}")

print("\n✅  Normalization complete. Proceed to script 04_carrier_analysis.py")
