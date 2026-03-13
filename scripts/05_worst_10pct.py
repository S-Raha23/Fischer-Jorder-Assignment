"""
=============================================================================
SCRIPT 05 — WORST 10% ANALYSIS
=============================================================================
Purpose : Identify the worst 10% of shipments by normalized cost, analyse
          their concentration by carrier / zone / service level / charge type,
          and quantify their contribution to total spend.

Input   : outputs/normalized_shipments.csv   (from script 03)
Output  : outputs/worst_10pct_shipments.csv
          outputs/worst_10pct_concentration.csv
          Console report with spend decomposition

Run     : python scripts/05_worst_10pct.py
=============================================================================
"""

import pandas as pd
import numpy as np
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent.parent
OUT_DIR  = BASE_DIR / "outputs"

norm = pd.read_csv(OUT_DIR / "normalized_shipments.csv", parse_dates=["Delivery_Date"])

# =============================================================================
# 1. IDENTIFY WORST 10%
# =============================================================================
print("=" * 70)
print("STEP 1 — IDENTIFY WORST 10% (90th PERCENTILE THRESHOLD)")
print("=" * 70)

total_shipments = len(norm)
total_spend     = norm["Normalized_Cost"].sum()

p90 = norm["Normalized_Cost"].quantile(0.90)
worst = norm[norm["Normalized_Cost"] >= p90].copy()
rest  = norm[norm["Normalized_Cost"] <  p90].copy()

worst_spend     = worst["Normalized_Cost"].sum()
worst_pct_spend = worst_spend / total_spend * 100
worst_avg       = worst["Normalized_Cost"].mean()
rest_avg        = rest["Normalized_Cost"].mean()
premium_over_rest = (worst_avg - rest_avg) / rest_avg * 100

print(f"\n  Total shipments          : {total_shipments}")
print(f"  90th percentile threshold: ${p90:.2f}")
print(f"  Worst 10% count          : {len(worst)}")
print(f"  Worst 10% total spend    : ${worst_spend:,.2f}")
print(f"  Total spend              : ${total_spend:,.2f}")
print(f"  Worst 10% share of spend : {worst_pct_spend:.1f}%")
print(f"\n  Avg cost — worst 10%     : ${worst_avg:.2f}")
print(f"  Avg cost — remaining 90% : ${rest_avg:.2f}")
print(f"  Premium vs rest          : +{premium_over_rest:.1f}%")


# =============================================================================
# 2. WHAT DRIVES THE COST IN THE WORST 10%?
# =============================================================================
print("\n" + "=" * 70)
print("STEP 2 — COST COMPOSITION IN WORST 10%")
print("=" * 70)

def pct(val, total):
    return val / total * 100 if total > 0 else 0

for label, subset in [("Worst 10%", worst), ("Remaining 90%", rest)]:
    total = subset["Normalized_Cost"].sum()
    base  = subset["Base_Cost"].sum()
    surch = subset["Surcharge_Cost"].sum()
    pen   = subset["Penalty_Cost"].sum()
    print(f"\n  {label}:")
    print(f"    Total spend     : ${total:,.2f}")
    print(f"    Base cost       : ${base:,.2f}  ({pct(base,total):.1f}%)")
    print(f"    Surcharge cost  : ${surch:,.2f}  ({pct(surch,total):.1f}%)")
    print(f"    Penalty cost    : ${pen:,.2f}  ({pct(pen,total):.1f}%)")


# =============================================================================
# 3. CONCENTRATION BY DIMENSION
# =============================================================================
print("\n" + "=" * 70)
print("STEP 3 — CONCENTRATION ANALYSIS")
print("=" * 70)

def concentration(df_sub, col, label):
    grp = (
        df_sub.groupby(col)
        .agg(
            Shipments       = ("Tracking_Number", "count"),
            Total_Spend     = ("Normalized_Cost", "sum"),
            Avg_Cost        = ("Normalized_Cost", "mean"),
            Avg_Penalty     = ("Penalty_Cost",    "mean"),
        )
        .reset_index()
        .sort_values("Total_Spend", ascending=False)
    )
    grp["Pct_Of_Worst_Shipments"] = grp["Shipments"] / len(df_sub) * 100
    grp["Pct_Of_Worst_Spend"]     = grp["Total_Spend"] / df_sub["Normalized_Cost"].sum() * 100
    print(f"\n  By {label}:")
    print(grp.to_string(index=False, float_format="{:.2f}".format))
    return grp

conc_carrier = concentration(worst, "Carrier", "Carrier")
conc_zone    = concentration(worst, "Zone",    "Zone")
conc_svc     = concentration(worst, "Service_Level", "Service Level")

# Penalty type breakdown in worst 10%
print("\n  Penalty Types in Worst 10%:")
pen_worst = worst[worst["Penalty_Types"].notna()]["Penalty_Types"]
all_pen = []
for pt in pen_worst:
    all_pen.extend([x.strip() for x in str(pt).split(";")])
pen_series = pd.Series(all_pen).value_counts()
print(pen_series.to_string())


# =============================================================================
# 4. SHIPMENT-LEVEL DETAIL FOR WORST 10%
# =============================================================================
print("\n" + "=" * 70)
print("STEP 4 — WORST 10% SHIPMENT DETAIL")
print("=" * 70)

worst_detail = worst.sort_values("Normalized_Cost", ascending=False)[[
    "Tracking_Number", "Carrier", "Service_Level", "Zone", "Weight_lbs",
    "Base_Cost", "Surcharge_Cost", "Penalty_Cost", "Normalized_Cost",
    "Raw_Total_Cost", "Penalty_Types",
]]
print(worst_detail.to_string(index=False, float_format="{:.2f}".format))

# Spend contribution per shipment
worst_detail = worst_detail.copy()
worst_detail["Pct_Of_Total_Spend"] = (
    worst_detail["Normalized_Cost"] / total_spend * 100
).round(2)

print(f"\n  Cumulative spend from worst 10%: "
      f"${worst_detail['Normalized_Cost'].sum():,.2f} "
      f"= {worst_pct_spend:.1f}% of all normalized spend")


# =============================================================================
# 5. ANOMALY SCORING — rank each shipment by how far above median it is
# =============================================================================
print("\n" + "=" * 70)
print("STEP 5 — ANOMALY SCORE (Cost vs Carrier-Zone Median Baseline)")
print("=" * 70)

# Build carrier-zone median baseline
baseline = (
    norm.groupby(["Carrier", "Zone"])["Normalized_Cost"]
    .median()
    .rename("Baseline_Median")
    .reset_index()
)
norm_scored = norm.merge(baseline, on=["Carrier","Zone"], how="left")
norm_scored["Anomaly_vs_Baseline"] = (
    norm_scored["Normalized_Cost"] - norm_scored["Baseline_Median"]
)
norm_scored["Anomaly_Score"] = (
    norm_scored["Anomaly_vs_Baseline"] / norm_scored["Baseline_Median"] * 100
).round(1)

top_anomalies = (
    norm_scored.sort_values("Anomaly_Score", ascending=False)
    .head(10)[["Tracking_Number","Carrier","Zone","Service_Level",
               "Normalized_Cost","Baseline_Median","Anomaly_Score",
               "Penalty_Types"]]
)
print(top_anomalies.to_string(index=False, float_format="{:.2f}".format))


# =============================================================================
# 6. SAVE OUTPUTS
# =============================================================================
worst.to_csv(OUT_DIR / "worst_10pct_shipments.csv", index=False)

conc_combined = pd.DataFrame({
    "Dimension": (
        ["Carrier"] * len(conc_carrier) +
        ["Zone"]    * len(conc_zone) +
        ["Service Level"] * len(conc_svc)
    ),
    "Value": (
        list(conc_carrier["Carrier"]) +
        [f"Zone {int(z)}" for z in conc_zone["Zone"]] +
        list(conc_svc["Service_Level"])
    ),
    "Shipments": (
        list(conc_carrier["Shipments"]) +
        list(conc_zone["Shipments"]) +
        list(conc_svc["Shipments"])
    ),
    "Total_Spend": (
        list(conc_carrier["Total_Spend"]) +
        list(conc_zone["Total_Spend"]) +
        list(conc_svc["Total_Spend"])
    ),
    "Pct_Of_Worst_Spend": (
        list(conc_carrier["Pct_Of_Worst_Spend"]) +
        list(conc_zone["Pct_Of_Worst_Spend"]) +
        list(conc_svc["Pct_Of_Worst_Spend"])
    ),
})
conc_combined.to_csv(OUT_DIR / "worst_10pct_concentration.csv", index=False)
norm_scored.to_csv(OUT_DIR / "normalized_with_anomaly_scores.csv", index=False)

print("\n✅  Worst-10% analysis complete. Proceed to script 06_build_excel.py")
