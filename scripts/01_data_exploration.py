"""
=============================================================================
SCRIPT 01 — DATA EXPLORATION & QUALITY AUDIT
=============================================================================
Purpose : Load the raw parcel invoice data, understand its structure,
          identify data quality issues, and print a full diagnostic report.
Input   : data/FJ_Assignment.xlsx
Output  : Console report (no file written — pure exploration)

Run     : python scripts/01_data_exploration.py
=============================================================================
"""

import pandas as pd
import numpy as np
from pathlib import Path

# ── paths ──────────────────────────────────────────────────────────────────
BASE_DIR  = Path(__file__).resolve().parent.parent
DATA_FILE = BASE_DIR / "data" / "FJ_Assignment.xlsx"

# ── 1. LOAD ────────────────────────────────────────────────────────────────
print("=" * 70)
print("STEP 1 — RAW DATA LOAD")
print("=" * 70)

df = pd.read_excel(DATA_FILE, sheet_name="FJ Assignment - Sheet1")

print(f"  Rows        : {df.shape[0]}")
print(f"  Columns     : {df.shape[1]}")
print(f"  Column names: {list(df.columns)}")
print()
print("  Data types:")
print(df.dtypes.to_string())
print()
print("  First 5 rows:")
print(df.head().to_string())

# ── 2. FIELD-BY-FIELD DIAGNOSTICS ─────────────────────────────────────────
print("\n" + "=" * 70)
print("STEP 2 — FIELD-BY-FIELD DIAGNOSTICS")
print("=" * 70)

# Carriers
print("\n  [Carrier Name] — value counts:")
print(df["Carrier Name"].value_counts().to_string())

# Service levels
print("\n  [Service Level] — value counts:")
print(df["Service Level"].value_counts().to_string())

# Zones
print("\n  [Zones] — value counts (raw, two formats present):")
print(df["Zones"].value_counts().to_string())

# Weights
print("\n  [Weight (lbs)] — value counts (mixed int / 'X lbs' string):")
print(df["Weight (lbs)"].value_counts().to_string())

# Charge Types
print("\n  [Charge Type] — full value counts:")
print(df["Charge Type"].value_counts().to_string())

# Charges
print("\n  [Charge] — descriptive stats:")
print(df["Charge"].describe().to_string())
print(f"\n  Charge value counts (top 10):")
print(df["Charge"].value_counts().head(10).to_string())

# Dates
print(f"\n  [Date of Delivery] — range:")
print(f"    Min : {df['Date of Delivery'].min()}")
print(f"    Max : {df['Date of Delivery'].max()}")
print(f"    Nulls: {df['Date of Delivery'].isnull().sum()}")

# Nulls across all columns
print("\n  Null counts per column:")
print(df.isnull().sum().to_string())

# ── 3. DATA QUALITY FLAGS ──────────────────────────────────────────────────
print("\n" + "=" * 70)
print("STEP 3 — DATA QUALITY FLAGS")
print("=" * 70)

# Weight normalization check
df["_weight_num"] = (
    df["Weight (lbs)"]
    .astype(str)
    .str.replace(" lbs", "", regex=False)
    .str.strip()
)
df["_weight_num"] = pd.to_numeric(df["_weight_num"], errors="coerce")

non_4 = df[df["_weight_num"] != 4]
print(f"\n  [DQ-01] Non-4-lb shipments : {len(non_4)} rows")
if len(non_4):
    print(non_4[["Tracking Number", "Carrier Name", "Weight (lbs)", "Charge Type"]].to_string())

# Zone format
zone_text = df[df["Zones"].astype(str).str.startswith("Zone ")]
print(f"\n  [DQ-02] 'Zone X' text format : {len(zone_text)} rows  (vs bare integers for the rest)")

# Future dates
future = df[df["Date of Delivery"] > pd.Timestamp("2025-06-30")]
print(f"\n  [DQ-03] Future dates (>2025-06): {len(future)} rows")
if len(future):
    print(f"    Date range of future rows: {future['Date of Delivery'].min()} → {future['Date of Delivery'].max()}")

# Duplicate tracking numbers
dups = df[df["Tracking Number"].duplicated(keep=False)]
print(f"\n  [DQ-04] Rows sharing a tracking number: {len(dups)}")
print(f"          Unique tracking numbers involved: {dups['Tracking Number'].nunique()}")

# Charge type name variants for same concept
weight_variants = df[df["Charge Type"].str.lower().str.contains("weight|ahs")]
print(f"\n  [DQ-05] Weight-related charge type name variants:")
print(weight_variants["Charge Type"].value_counts().to_string())

# International / foreign charges
foreign_kw = ["australia", "canada", "british columbia", "brokerage", "customs",
              "broker", "duty", "gst", "pst", "hst"]
mask_foreign = df["Charge Type"].str.lower().apply(
    lambda x: any(kw in x for kw in foreign_kw)
)
print(f"\n  [DQ-06] Foreign/international charge types: {mask_foreign.sum()} rows")
print(df[mask_foreign]["Charge Type"].value_counts().to_string())

# ── 4. STRUCTURAL SEGMENTS ────────────────────────────────────────────────
print("\n" + "=" * 70)
print("STEP 4 — TWO STRUCTURAL SEGMENTS IN THE DATASET")
print("=" * 70)

seg1 = df.iloc[:20]
seg2 = df.iloc[20:]
print(f"\n  Segment A (rows 0–19)  : {len(seg1)} rows — 'Zone X' format, integer weights, surcharge-only lines")
print(f"  Segment B (rows 20–213): {len(seg2)} rows — numeric zones, 'X lbs' weights, mixed charge catalog")

print(f"\n  Segment A unique charge types:")
print(seg1["Charge Type"].unique().tolist())

print(f"\n  Segment B charge type family summary (by prefix):")
families: dict = {}
for ct in seg2["Charge Type"].unique():
    key = ct.split(" - ")[0] if " - " in ct else ct.split()[0]
    families.setdefault(key, 0)
    families[key] += 1
for k, v in sorted(families.items(), key=lambda x: -x[1]):
    print(f"    {k:<35} {v} variants")

print("\n✅  Exploration complete. Proceed to script 02_charge_taxonomy.py")
