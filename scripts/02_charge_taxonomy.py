"""
=============================================================================
SCRIPT 02 — CHARGE TAXONOMY ENGINE
=============================================================================
Purpose : Define and apply the four-category charge classification taxonomy.
          Every charge type in the dataset is mapped to one of:
            BASE      — core freight cost (always include)
            SURCHARGE — structural, unavoidable, geography/demand driven (include)
            PENALTY   — avoidable, shipper-controllable (include, flagged)
            EXCLUDED  — billing artifacts, foreign taxes, templates (exclude)

Input   : data/FJ_Assignment.xlsx
Output  : Prints taxonomy summary; taxonomy function imported by script 03.

Run     : python scripts/02_charge_taxonomy.py
=============================================================================
"""

import pandas as pd
from pathlib import Path

BASE_DIR  = Path(__file__).resolve().parent.parent
DATA_FILE = BASE_DIR / "data" / "FJ_Assignment.xlsx"


# =============================================================================
# CORE TAXONOMY FUNCTION
# =============================================================================
def classify_charge(charge_type: str) -> tuple[str, str]:
    """
    Classify a charge type string into a category and return the reasoning.

    Returns
    -------
    (category, reason)
        category : one of 'BASE', 'SURCHARGE', 'PENALTY', 'EXCLUDED'
        reason   : human-readable explanation for the decision
    """
    ct = charge_type.strip().lower()

    # ── EXCLUDED ─────────────────────────────────────────────────────────────

    # 1) Weekly billing reconciliation artifacts — not tied to individual shipments
    if ct.startswith("billing adjustment"):
        return (
            "EXCLUDED",
            "Periodic billing reconciliation artifact (weekly week-ending entries). "
            "Not a per-shipment charge — would double-count corrected amounts.",
        )

    # 2) Future Day Pickup template lines — tariff catalog, not actual charges
    if ct.startswith("future day pickup"):
        return (
            "EXCLUDED",
            "Carrier tariff catalog / template entry. Not an actual incurred charge — "
            "these appear as a repeated pattern across all tracking numbers and all carriers.",
        )

    # 3) Generic adjustment / credit lines — net corrections, not gross costs
    adjustment_exact = {
        "adjustment",
        "fuel surcharge adjustment",
        "delivery area surcharge adjustment",
        "delivery area surcharge - extended adjustment",
        "delivery confirmation signature adjustment",
        "delivery confirmation signature - commercial adjustment",
        "signature required adjustment",
    }
    if ct in adjustment_exact:
        return (
            "EXCLUDED",
            "Generic billing correction or credit. Net effect already captured in "
            "base/surcharge lines — including would distort gross cost model.",
        )

    # 4) International / foreign taxes — not applicable to India domestic shipments
    foreign_exact = {
        "australia gst", "british columbia pst", "canada gst",
        "ca british columbia pst", "ca customs hst", "brokerage gst",
        "customs gst", "customs ot", "customs warehouse", "cv duty",
        "cst additional duty", "duty amount", "duty and tax forwarding surcharge",
        "customs duty", "complex entry", "electronic entry for formal entry",
        "electronic export information fee", "entry prep fee",
        "export clearance fee", "export f/c reversal penalty fee",
        "agri processing fee", "alternate broker", "broker fee",
        "brokerage fees", "disbursement fee",
    }
    if ct in foreign_exact:
        return (
            "EXCLUDED",
            "International/foreign tax or brokerage fee — not applicable to India "
            "domestic carrier shipments. Likely from a mixed international billing feed.",
        )

    # 5) Declared value / insurance — discretionary shipper opt-in
    if ct in {"declared value", "declared value charge"}:
        return (
            "EXCLUDED",
            "Insurance opt-in charge — shipper discretionary, not a standard "
            "per-shipment shipping cost.",
        )

    # ── BASE ──────────────────────────────────────────────────────────────────

    if ct in {"freight", "base rate", "freight charge"}:
        return (
            "BASE",
            "Core freight charge — the fundamental per-shipment cost of moving "
            "the parcel from origin to destination.",
        )

    # ── SURCHARGE ────────────────────────────────────────────────────────────

    # Fuel surcharge — unavoidable operating cost pass-through
    if "fuel surcharge" in ct and "adjustment" not in ct:
        return (
            "SURCHARGE",
            "Fuel surcharge — structural, carrier-wide operating cost component. "
            "Unavoidable; tracked separately from base rate.",
        )

    # Domestic taxes — mandatory statutory obligations
    if ct in {"additional tax", "additional vat charge"}:
        return (
            "SURCHARGE",
            "Domestic tax charge — mandatory statutory cost (VAT/GST). "
            "Must be included in total shipping cost comparison.",
        )

    # Delivery area surcharges (DAS) — geography-driven, unavoidable for a given lane
    das_set = {
        "das comm", "das extended comm", "das extended resi",
        "das remote comm", "das remote resi", "das resi",
        "delivery area surcharge", "delivery area surcharge - extended",
        "extended area surcharge", "extended area p/u surcharge-origin",
        "remote area delivery surcharge", "out of area delivery surcharge",
        "early surcharge", "rural area surcharge",
    }
    if ct in das_set:
        return (
            "SURCHARGE",
            "Delivery area surcharge (DAS) — geography-driven cost. Unavoidable "
            "for the given origin-destination lane; part of true lane cost.",
        )

    # Demand surcharges — carrier peak/capacity pricing
    if ct.startswith("demand surcharge"):
        return (
            "SURCHARGE",
            "Demand/peak surcharge — carrier capacity pricing. Structural and "
            "predictable; part of the effective rate for the service period.",
        )

    # Administrative fees — routine carrier billing overhead
    if ct in {"admin. fees"}:
        return (
            "SURCHARGE",
            "Administrative fee — routine carrier billing overhead. "
            "Consistent across shipments; included as structural cost.",
        )

    # ── PENALTY ──────────────────────────────────────────────────────────────

    # Weight / handling discrepancies — avoidable with accurate declarations
    weight_penalty_set = {
        "addl. handling weight", "additional weight charge",
        "ahs - weight", "additional weight charge",
    }
    if ct in weight_penalty_set or any(
        kw in ct for kw in ["additional weight", "addl. handling weight", "ahs - weight"]
    ):
        return (
            "PENALTY",
            "Weight/dimensional penalty — triggered when declared weight differs "
            "from actual billed weight. Avoidable with accurate shipment declarations.",
        )

    # Address correction — shipper data quality failure
    if "address correction" in ct:
        return (
            "PENALTY",
            "Address correction fee — charged when the carrier must correct a "
            "bad address. Entirely avoidable with validated address data at pickup.",
        )

    # Signature services — optional service upgrade
    if "signature" in ct or "adult signature" in ct:
        return (
            "PENALTY",
            "Signature surcharge — optional add-on service (not required for standard "
            "shoe shipments). Flagged as avoidable premium service cost.",
        )

    # Weekend / special delivery premiums — optional scheduling
    if ct in {"saturday delivery", "sunday delivery", "saturday pickup", "sunday pickup"}:
        return (
            "PENALTY",
            "Weekend delivery premium — optional scheduling surcharge. "
            "Avoidable by routing shipments on standard weekday schedules.",
        )

    # Oversize / overweight / large package
    if any(kw in ct for kw in ["oversize", "overweight", "large package"]):
        return (
            "PENALTY",
            "Oversize/overweight penalty — triggered by packaging exceeding carrier "
            "standard dimensions. Controllable by shipper through packaging choices.",
        )

    # Hazardous materials
    if "hazardous" in ct:
        return (
            "PENALTY",
            "Hazardous materials surcharge — triggered by product classification. "
            "Avoidable through proper material sourcing or routing.",
        )

    # COD fees — optional payment method
    if "cod" in ct:
        return (
            "PENALTY",
            "Cash-on-delivery fee — optional payment method. "
            "Avoidable by switching to prepaid payment models.",
        )

    # Prohibited items
    if "prohibited" in ct:
        return (
            "PENALTY",
            "Prohibited items fee — entirely avoidable compliance/classification issue.",
        )

    # ── DEFAULT ──────────────────────────────────────────────────────────────
    # Any unrecognized charge → conservative SURCHARGE inclusion
    return (
        "SURCHARGE",
        "Unrecognized charge type — included conservatively as a SURCHARGE. "
        "Review manually to confirm correct classification.",
    )


# =============================================================================
# TAXONOMY VALIDATION — run against full dataset when called directly
# =============================================================================
if __name__ == "__main__":

    df = pd.read_excel(DATA_FILE, sheet_name="FJ Assignment - Sheet1")

    # Apply taxonomy
    df[["Charge_Category", "Classification_Reason"]] = df["Charge Type"].apply(
        lambda x: pd.Series(classify_charge(x))
    )

    print("=" * 70)
    print("CHARGE TAXONOMY — CLASSIFICATION RESULTS")
    print("=" * 70)

    # Category-level summary
    summary = (
        df.groupby("Charge_Category")
        .agg(
            Row_Count=("Charge", "count"),
            Unique_Charge_Types=("Charge Type", "nunique"),
            Total_Charge=("Charge", "sum"),
            Avg_Charge=("Charge", "mean"),
        )
        .reset_index()
    )
    print("\n  Category Summary:")
    print(summary.to_string(index=False))

    print("\n  Rows included in normalized model (BASE + SURCHARGE + PENALTY):",
          df[df["Charge_Category"].isin(["BASE","SURCHARGE","PENALTY"])].shape[0])
    print("  Rows excluded (EXCLUDED):",
          df[df["Charge_Category"] == "EXCLUDED"].shape[0])

    # Per-charge-type detail
    print("\n  Full taxonomy mapping (sorted by category then total charge):")
    detail = (
        df.groupby(["Charge_Category", "Charge Type"])
        .agg(Count=("Charge", "count"), Total=("Charge", "sum"))
        .reset_index()
        .sort_values(["Charge_Category", "Total"], ascending=[True, False])
    )
    print(detail.to_string(index=False))

    print("\n✅  Taxonomy validated. Import classify_charge() in script 03.")
