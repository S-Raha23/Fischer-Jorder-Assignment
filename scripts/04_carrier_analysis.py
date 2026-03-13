"""
=============================================================================
SCRIPT 04 — CARRIER ANALYSIS
=============================================================================
Purpose : Compute carrier-level benchmarks (raw vs normalized), quantify
          how normalization changes cost rankings, and analyse by zone and
          service level.

Input   : outputs/normalized_shipments.csv   (from script 03)
          outputs/raw_with_taxonomy.csv       (from script 03)
Output  : outputs/carrier_comparison.csv
          outputs/zone_analysis.csv
          outputs/service_level_analysis.csv
          Console report with rank-shift analysis

Run     : python scripts/04_carrier_analysis.py
=============================================================================
"""

import pandas as pd
import numpy as np
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent.parent
OUT_DIR  = BASE_DIR / "outputs"

norm = pd.read_csv(OUT_DIR / "normalized_shipments.csv", parse_dates=["Delivery_Date"])
raw  = pd.read_csv(OUT_DIR / "raw_with_taxonomy.csv")

# =============================================================================
# 1. CARRIER-LEVEL BENCHMARKING
# =============================================================================
print("=" * 70)
print("CARRIER BENCHMARKING — RAW vs NORMALIZED")
print("=" * 70)

carrier = (
    norm.groupby("Carrier")
    .agg(
        Shipment_Count       = ("Tracking_Number", "count"),
        Avg_Normalized_Cost  = ("Normalized_Cost",  "mean"),
        Avg_Raw_Cost         = ("Raw_Total_Cost",    "mean"),
        Total_Norm_Spend     = ("Normalized_Cost",   "sum"),
        Total_Raw_Spend      = ("Raw_Total_Cost",    "sum"),
        Avg_Base_Cost        = ("Base_Cost",         "mean"),
        Avg_Surcharge_Cost   = ("Surcharge_Cost",    "mean"),
        Avg_Penalty_Cost     = ("Penalty_Cost",      "mean"),
        Shipments_W_Penalty  = ("Has_Penalty",       "sum"),
        Avg_Surcharge_Pct    = ("Surcharge_Pct",     "mean"),
        Avg_Penalty_Pct      = ("Penalty_Pct",       "mean"),
    )
    .reset_index()
)

# Derived
carrier["Norm_Change_Per_Ship"] = (
    carrier["Avg_Normalized_Cost"] - carrier["Avg_Raw_Cost"]
)
carrier["Norm_Change_Pct"] = (
    (carrier["Avg_Normalized_Cost"] - carrier["Avg_Raw_Cost"])
    / carrier["Avg_Raw_Cost"] * 100
)
carrier["Penalty_Rate_Pct"] = (
    carrier["Shipments_W_Penalty"] / carrier["Shipment_Count"] * 100
)

# Rank before and after normalization (1 = cheapest)
carrier["Rank_Raw"]  = carrier["Avg_Raw_Cost"].rank().astype(int)
carrier["Rank_Norm"] = carrier["Avg_Normalized_Cost"].rank().astype(int)
carrier["Rank_Shift"] = carrier["Rank_Raw"] - carrier["Rank_Norm"]

carrier = carrier.sort_values("Avg_Normalized_Cost")

print("\n  Avg cost per shipment — Raw vs Normalized:")
display_cols = [
    "Carrier", "Shipment_Count", "Avg_Raw_Cost", "Avg_Normalized_Cost",
    "Norm_Change_Per_Ship", "Norm_Change_Pct", "Rank_Raw", "Rank_Norm", "Rank_Shift",
]
print(carrier[display_cols].to_string(index=False, float_format="{:.2f}".format))

print("\n  Interpretation of rank shifts:")
for _, row in carrier.iterrows():
    shift = int(row["Rank_Shift"])
    direction = "↑ improved" if shift > 0 else ("↓ worsened" if shift < 0 else "→ unchanged")
    print(
        f"    {row['Carrier']:<18}: "
        f"Raw rank #{int(row['Rank_Raw'])} → Norm rank #{int(row['Rank_Norm'])}  "
        f"({direction} by {abs(shift)} place{'s' if abs(shift)!=1 else ''})"
    )

print("\n  How much does normalization change carrier costs?")
print(f"    Max reduction : {carrier['Norm_Change_Pct'].min():.1f}%  ({carrier.loc[carrier['Norm_Change_Pct'].idxmin(),'Carrier']})")
print(f"    Min reduction : {carrier['Norm_Change_Pct'].max():.1f}%  ({carrier.loc[carrier['Norm_Change_Pct'].idxmax(),'Carrier']})")
print(f"    Overall       : ${carrier['Avg_Raw_Cost'].mean():.2f} raw → ${carrier['Avg_Normalized_Cost'].mean():.2f} normalized")


# =============================================================================
# 2. ZONE-LEVEL ANALYSIS
# =============================================================================
print("\n" + "=" * 70)
print("ZONE-LEVEL ANALYSIS")
print("=" * 70)

zone = (
    norm.groupby("Zone")
    .agg(
        Shipments       = ("Tracking_Number", "count"),
        Avg_Norm_Cost   = ("Normalized_Cost",  "mean"),
        Avg_Raw_Cost    = ("Raw_Total_Cost",    "mean"),
        Total_Spend     = ("Normalized_Cost",   "sum"),
        Avg_Base        = ("Base_Cost",         "mean"),
        Avg_Surcharge   = ("Surcharge_Cost",    "mean"),
        Avg_Penalty     = ("Penalty_Cost",      "mean"),
        Penalty_Rate    = ("Has_Penalty",       lambda x: x.mean() * 100),
    )
    .reset_index()
    .sort_values("Zone")
)

print(zone.to_string(index=False, float_format="{:.2f}".format))

print("\n  Zone cost gradient insight:")
if len(zone) > 1:
    lo = zone.loc[zone["Avg_Norm_Cost"].idxmin()]
    hi = zone.loc[zone["Avg_Norm_Cost"].idxmax()]
    print(f"    Cheapest zone: Zone {int(lo['Zone'])}  ${lo['Avg_Norm_Cost']:.2f}/shipment")
    print(f"    Costliest zone: Zone {int(hi['Zone'])}  ${hi['Avg_Norm_Cost']:.2f}/shipment")
    pct_gap = (hi["Avg_Norm_Cost"] - lo["Avg_Norm_Cost"]) / lo["Avg_Norm_Cost"] * 100
    print(f"    Cost uplift across zones: +{pct_gap:.1f}%")


# =============================================================================
# 3. SERVICE LEVEL ANALYSIS
# =============================================================================
print("\n" + "=" * 70)
print("SERVICE LEVEL ANALYSIS")
print("=" * 70)

svc = (
    norm.groupby("Service_Level")
    .agg(
        Shipments     = ("Tracking_Number", "count"),
        Avg_Norm_Cost = ("Normalized_Cost",  "mean"),
        Avg_Base      = ("Base_Cost",        "mean"),
        Avg_Surcharge = ("Surcharge_Cost",   "mean"),
        Avg_Penalty   = ("Penalty_Cost",     "mean"),
        Penalty_Rate  = ("Has_Penalty",      lambda x: x.mean() * 100),
    )
    .reset_index()
    .sort_values("Avg_Norm_Cost", ascending=False)
)

svc["Penalty_Share_Pct"] = svc["Avg_Penalty"] / svc["Avg_Norm_Cost"] * 100
print(svc.to_string(index=False, float_format="{:.2f}".format))

print("\n  High-penalty service levels (avoidable spend flag):")
high_pen = svc[svc["Penalty_Share_Pct"] > 30]
for _, row in high_pen.iterrows():
    print(f"    {row['Service_Level']:<15}: {row['Penalty_Share_Pct']:.0f}% of cost is penalties")


# =============================================================================
# 4. CARRIER × ZONE CROSS-TAB
# =============================================================================
print("\n" + "=" * 70)
print("CARRIER × ZONE CROSS-TAB — Avg Normalized Cost")
print("=" * 70)

cross = (
    norm.groupby(["Carrier", "Zone"])["Normalized_Cost"]
    .mean()
    .unstack(fill_value=0)
    .round(2)
)
print(cross.to_string())


# =============================================================================
# 5. SAVE OUTPUTS
# =============================================================================
carrier.to_csv(OUT_DIR / "carrier_comparison.csv", index=False)
zone.to_csv(OUT_DIR / "zone_analysis.csv", index=False)
svc.to_csv(OUT_DIR / "service_level_analysis.csv", index=False)

print("\n✅  Carrier analysis complete. Proceed to script 05_worst_10pct.py")
