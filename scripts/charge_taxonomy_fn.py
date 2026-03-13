"""
charge_taxonomy_fn.py
---------------------
Importable module exposing the classify_charge() function used throughout
the FJ Shoes shipment cost normalization pipeline.

Imported by:
  scripts/03_normalization_engine.py
  scripts/06_build_excel.py
"""


def classify_charge(charge_type: str) -> tuple:
    """
    Classify a charge type string into a category and return the reasoning.

    Parameters
    ----------
    charge_type : str
        Raw charge type string from the invoice dataset.

    Returns
    -------
    (category, reason) : tuple[str, str]
        category : 'BASE' | 'SURCHARGE' | 'PENALTY' | 'EXCLUDED'
        reason   : human-readable explanation for the classification decision
    """
    ct = str(charge_type).strip().lower()

    # ── EXCLUDED ─────────────────────────────────────────────────────────────

    if ct.startswith("billing adjustment"):
        return ("EXCLUDED",
                "Weekly billing reconciliation artifact — not a per-shipment charge. "
                "Including would double-count negotiated corrections.")

    if ct.startswith("future day pickup"):
        return ("EXCLUDED",
                "Carrier tariff catalog template entry — not an actual incurred charge. "
                "Appears as a repeated pattern across all tracking numbers and carriers.")

    adjustment_exact = {
        "adjustment", "fuel surcharge adjustment",
        "delivery area surcharge adjustment",
        "delivery area surcharge - extended adjustment",
        "delivery confirmation signature adjustment",
        "delivery confirmation signature - commercial adjustment",
        "signature required adjustment",
    }
    if ct in adjustment_exact:
        return ("EXCLUDED",
                "Generic billing correction or credit — net effect already captured. "
                "Including would distort gross cost model.")

    foreign_exact = {
        "australia gst", "british columbia pst", "canada gst",
        "ca british columbia pst", "ca customs hst", "brokerage gst",
        "customs gst", "customs ot", "customs warehouse", "cv duty",
        "cst additional duty", "duty amount",
        "duty and tax forwarding surcharge", "customs duty",
        "complex entry", "electronic entry for formal entry",
        "electronic export information fee", "entry prep fee",
        "export clearance fee", "export f/c reversal penalty fee",
        "agri processing fee", "alternate broker", "broker fee",
        "brokerage fees", "disbursement fee",
    }
    if ct in foreign_exact:
        return ("EXCLUDED",
                "International / foreign tax or brokerage — not applicable to India "
                "domestic carrier shipments.")

    if ct in {"declared value", "declared value charge"}:
        return ("EXCLUDED",
                "Insurance opt-in — shipper discretionary, not a standard shipping cost.")

    # ── BASE ──────────────────────────────────────────────────────────────────

    if ct in {"freight", "base rate", "freight charge"}:
        return ("BASE",
                "Core freight charge — fundamental per-shipment cost of moving the parcel.")

    # ── SURCHARGE ────────────────────────────────────────────────────────────

    if "fuel surcharge" in ct and "adjustment" not in ct:
        return ("SURCHARGE",
                "Fuel surcharge — structural, unavoidable operating cost pass-through.")

    if ct in {"additional tax", "additional vat charge"}:
        return ("SURCHARGE",
                "Domestic tax — mandatory statutory charge (VAT/GST).")

    das_set = {
        "das comm", "das extended comm", "das extended resi",
        "das remote comm", "das remote resi", "das resi",
        "delivery area surcharge", "delivery area surcharge - extended",
        "extended area surcharge", "extended area p/u surcharge-origin",
        "remote area delivery surcharge", "out of area delivery surcharge",
        "early surcharge", "rural area surcharge",
    }
    if ct in das_set:
        return ("SURCHARGE",
                "Delivery area surcharge (DAS) — geography-driven, unavoidable for lane.")

    if ct.startswith("demand surcharge"):
        return ("SURCHARGE",
                "Demand/peak surcharge — carrier capacity pricing, structural cost.")

    if ct in {"admin. fees"}:
        return ("SURCHARGE",
                "Administrative fee — routine carrier billing overhead.")

    # ── PENALTY ──────────────────────────────────────────────────────────────

    weight_set = {
        "addl. handling weight", "additional weight charge", "ahs - weight",
    }
    if ct in weight_set or any(
        kw in ct for kw in ["additional weight", "addl. handling weight", "ahs - weight"]
    ):
        return ("PENALTY",
                "Weight/dimensional penalty — avoidable with accurate shipment declarations.")

    if "address correction" in ct:
        return ("PENALTY",
                "Address correction fee — avoidable with validated address data.")

    if "signature" in ct or "adult signature" in ct:
        return ("PENALTY",
                "Signature surcharge — optional add-on service, flagged as avoidable.")

    if ct in {"saturday delivery", "sunday delivery",
              "saturday pickup", "sunday pickup"}:
        return ("PENALTY",
                "Weekend delivery premium — avoidable by routing on weekday schedules.")

    if any(kw in ct for kw in ["oversize", "overweight", "large package"]):
        return ("PENALTY",
                "Oversize/overweight penalty — controllable through packaging choices.")

    if "hazardous" in ct:
        return ("PENALTY",
                "Hazmat surcharge — avoidable through product classification.")

    if "cod" in ct:
        return ("PENALTY",
                "COD fee — optional payment method, avoidable with prepaid models.")

    if "prohibited" in ct:
        return ("PENALTY",
                "Prohibited items fee — entirely avoidable compliance issue.")

    # ── DEFAULT ──────────────────────────────────────────────────────────────
    return ("SURCHARGE",
            "Unrecognized charge type — included conservatively as SURCHARGE. "
            "Recommend manual review.")
