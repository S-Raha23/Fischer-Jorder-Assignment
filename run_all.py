"""
=============================================================================
run_all.py  —  MASTER PIPELINE
=============================================================================
Runs all 6 scripts in sequence to reproduce the full analysis from scratch.

Usage
-----
    python run_all.py               # full pipeline
    python run_all.py --skip-excel  # skip workbook build (faster dev loop)

Output files produced
---------------------
    outputs/raw_with_taxonomy.csv
    outputs/normalized_shipments.csv
    outputs/excluded_charges.csv
    outputs/carrier_comparison.csv
    outputs/zone_analysis.csv
    outputs/service_level_analysis.csv
    outputs/worst_10pct_shipments.csv
    outputs/worst_10pct_concentration.csv
    outputs/normalized_with_anomaly_scores.csv
    outputs/FJ_Shipment_Cost_Model.xlsx
=============================================================================
"""

import sys
import time
import subprocess
from pathlib import Path

ROOT    = Path(__file__).resolve().parent
SCRIPTS = [
    ("01_data_exploration",    "Data Exploration & Quality Audit"),
    ("02_charge_taxonomy",     "Charge Taxonomy Engine"),
    ("03_normalization_engine","Normalization Engine"),
    ("04_carrier_analysis",    "Carrier Analysis"),
    ("05_worst_10pct",         "Worst 10% Analysis"),
    ("07_build_visual_excel",  "Visual Excel Workbook Builder"),
]

skip_excel = "--skip-excel" in sys.argv

print("=" * 70)
print("  FJ SHOES INDIA — SHIPMENT COST NORMALIZATION PIPELINE")
print("=" * 70)
print()

total_start = time.time()
results = []

for script_name, label in SCRIPTS:
    if skip_excel and script_name == "06_build_excel":
        print(f"  [SKIP]  {label}")
        continue

    script_path = ROOT / "scripts" / f"{script_name}.py"
    print(f"  [RUN ]  {label}")
    print(f"          {script_path.name}")

    start = time.time()
    proc  = subprocess.run(
        [sys.executable, str(script_path)],
        capture_output=True,
        text=True,
        cwd=str(ROOT),
    )
    elapsed = time.time() - start

    if proc.returncode == 0:
        print(f"          ✅  OK  ({elapsed:.1f}s)")
        results.append((label, "OK", elapsed))
    else:
        print(f"          ❌  FAILED  ({elapsed:.1f}s)")
        print("─" * 50)
        print(proc.stderr[-2000:] if proc.stderr else "(no stderr)")
        print("─" * 50)
        results.append((label, "FAILED", elapsed))
        sys.exit(1)
    print()

total_elapsed = time.time() - total_start

print("=" * 70)
print("  PIPELINE SUMMARY")
print("=" * 70)
for label, status, elapsed in results:
    icon = "✅" if status == "OK" else "❌"
    print(f"  {icon}  {label:<40} {elapsed:.1f}s")
print(f"\n  Total time: {total_elapsed:.1f}s")
print()
print("  Output files:")
out_dir = ROOT / "outputs"
for f in sorted(out_dir.glob("*")):
    size = f.stat().st_size
    print(f"    {f.name:<45} {size/1024:.1f} KB")
print()
print("✅  All done. Open outputs/First_Model.xlsx for results.")
