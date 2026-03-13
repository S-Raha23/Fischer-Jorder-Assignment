"""
=============================================================================
SCRIPT 06 — EXCEL WORKBOOK BUILDER
=============================================================================
Purpose : Assemble all analysis results into a single, professionally
          formatted 8-sheet Excel workbook.

Sheet layout
  1. Executive Summary     — KPIs, carrier table, key findings
  2. Raw Data & Audit      — 214 rows colour-coded by taxonomy category
  3. Charge Taxonomy       — every charge type with decision + rationale
  4. Normalized Shipments  — one row per shipment, cost breakdown
  5. Carrier Analysis      — carrier / zone / service-level benchmarks
  6. Worst 10% Analysis    — outlier shipments, concentration, spend share
  7. Assumptions & Method  — full audit trail, 10 assumptions
  8. Data Quality Report   — 7 DQ issues with severity and handling

Input   : All CSVs in outputs/  (produced by scripts 03-05)
          data/FJ_Assignment.xlsx (raw file)
Output  : outputs/FJ_Shipment_Cost_Model.xlsx

Run     : python scripts/06_build_excel.py
=============================================================================
"""

import pandas as pd
import numpy as np
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import ColorScaleRule
import sys
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from charge_taxonomy_fn import classify_charge

BASE_DIR = Path(__file__).resolve().parent.parent
OUT_DIR  = BASE_DIR / "outputs"
DATA_FILE= BASE_DIR / "data" / "FJ_Assignment.xlsx"

# ── Load analysis outputs ────────────────────────────────────────────────────
norm     = pd.read_csv(OUT_DIR / "normalized_shipments.csv", parse_dates=["Delivery_Date"])
carrier  = pd.read_csv(OUT_DIR / "carrier_comparison.csv")
zone     = pd.read_csv(OUT_DIR / "zone_analysis.csv")
svc      = pd.read_csv(OUT_DIR / "service_level_analysis.csv")
worst    = pd.read_csv(OUT_DIR / "worst_10pct_shipments.csv")
df_raw   = pd.read_excel(DATA_FILE, sheet_name="FJ Assignment - Sheet1")

# Re-apply taxonomy to raw for Sheet 2
df_raw[["Charge_Category","Classification_Reason"]] = df_raw["Charge Type"].apply(
    lambda x: pd.Series(classify_charge(x))
)

# Key numbers
total_spend      = norm["Normalized_Cost"].sum()
excluded_spend   = df_raw[df_raw["Charge_Category"]=="EXCLUDED"]["Charge"].sum()
raw_all_spend    = df_raw["Charge"].sum()
threshold_90     = norm["Normalized_Cost"].quantile(0.90)
worst_spend      = worst["Normalized_Cost"].sum()
worst_pct        = worst_spend / total_spend * 100

# Charge contribution table
charge_contrib = (
    df_raw.groupby(["Charge_Category","Charge Type"])
    .agg(Count=("Charge","count"), Total=("Charge","sum"), Avg=("Charge","mean"))
    .reset_index()
    .sort_values(["Charge_Category","Total"], ascending=[True,False])
)

# =============================================================================
# STYLE HELPERS
# =============================================================================
PALETTE = {
    "navy":        "1B3A6B",
    "teal":        "0D6E82",
    "orange":      "E8732A",
    "green":       "2D7D46",
    "red":         "C0392B",
    "amber":       "E67E22",
    "purple":      "6C3483",
    "dark":        "17202A",
    "lt_blue":     "EBF5FB",
    "lt_green":    "EAFAF1",
    "lt_red":      "FDEDEC",
    "lt_amber":    "FEF9E7",
    "lt_purple":   "F5EEF8",
    "lt_grey":     "F2F3F4",
    "mid_grey":    "D5D8DC",
    "base_bg":     "E9F7EF",
    "surch_bg":    "EBF5FB",
    "penalty_bg":  "FDEBD0",
    "excl_bg":     "F5EEF8",
    "white":       "FFFFFF",
}

CAT_COLORS = {
    "BASE":      PALETTE["base_bg"],
    "SURCHARGE": PALETTE["surch_bg"],
    "PENALTY":   PALETTE["penalty_bg"],
    "EXCLUDED":  PALETTE["excl_bg"],
}

def fill(hex_):     return PatternFill("solid", fgColor=hex_)
def thin_border():
    s = Side(style="thin")
    return Border(left=s, right=s, top=s, bottom=s)
def font(size=10, bold=False, color="1C2833", italic=False, name="Arial"):
    return Font(name=name, size=size, bold=bold, color=color, italic=italic)
def align(h="center", v="center", wrap=False):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap)

def set_col_widths(ws, widths: dict):
    for col, w in widths.items():
        ws.column_dimensions[col].width = w

def write_header(ws, row, headers, fill_hex, font_color="FFFFFF", size=9, height=26):
    ws.row_dimensions[row].height = height
    for c, text in enumerate(headers, 1):
        cell = ws.cell(row=row, column=c, value=text)
        cell.fill       = fill(fill_hex)
        cell.font       = font(size=size, bold=True, color=font_color)
        cell.alignment  = align(wrap=True)
        cell.border     = thin_border()

def write_row(ws, row, values, bg=None, bold_cols=None, num_fmt=None, row_h=15):
    ws.row_dimensions[row].height = row_h
    for c, val in enumerate(values, 1):
        cell = ws.cell(row=row, column=c, value=val)
        cell.font      = font(bold=(bold_cols and c in bold_cols))
        cell.alignment = align(h="left" if c == 1 else "center", wrap=True)
        cell.border    = thin_border()
        if bg:
            cell.fill  = fill(bg)
        if num_fmt and c in num_fmt:
            cell.number_format = num_fmt[c]

def title_bar(ws, row, text, bg, col_span, sub="", height=28):
    for c in range(1, col_span+1):
        ws.cell(row, c).fill = fill(bg)
    ws.row_dimensions[row].height = height
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=col_span)
    cell = ws.cell(row, 1, text)
    cell.font      = font(size=13, bold=True, color="FFFFFF")
    cell.alignment = align(h="center")
    if sub:
        ws.row_dimensions[row+1].height = 20
        for c in range(1, col_span+1):
            ws.cell(row+1, c).fill = fill(bg)
        ws.merge_cells(start_row=row+1, start_column=1, end_row=row+1, end_column=col_span)
        sc = ws.cell(row+1, 1, sub)
        sc.font      = font(size=9, italic=True, color="BDC3C7")
        sc.alignment = align(h="center")


# =============================================================================
# BUILD WORKBOOK
# =============================================================================
wb = Workbook()
wb.remove(wb.active)


# ─────────────────────────────────────────────────────────────────────────────
# SHEET 1 — EXECUTIVE SUMMARY
# ─────────────────────────────────────────────────────────────────────────────
ws1 = wb.create_sheet("1. Executive Summary")
ws1.sheet_view.showGridLines = False
ws1.freeze_panes = "A6"

# Title bar
title_bar(
    ws1, 1,
    "📦  FJ Shoes  |  Shipment Cost Normalization Model  |  Carrier Benchmarking Report  |  USD",
    PALETTE["navy"], 13,
    sub="214 raw charge lines  →  46 normalized shipments  ·  9 carriers  ·  All amounts in USD ($)  ·  Taxonomy: BASE | SURCHARGE | PENALTY | EXCLUDED",
)

# ── KPI tiles (row 4-6) ────────────────────────────────────────────────────
kpis = [
    ("Total Raw Spend",        f"${raw_all_spend:,.2f}",      PALETTE["navy"]),
    ("Excluded Charges",       f"${excluded_spend:,.2f}",      PALETTE["teal"]),
    ("Normalized Spend",       f"${total_spend:,.2f}",         PALETTE["green"]),
    ("Avg Cost/Shipment",      f"${norm['Normalized_Cost'].mean():,.2f}", PALETTE["teal"]),
    ("Normalized Shipments",   "46",                            PALETTE["navy"]),
    ("Carriers Benchmarked",   "9",                             PALETTE["orange"]),
    ("Cheapest Carrier",       "FedEx $17.19",                  PALETTE["green"]),
    ("Most Expensive",         "Safe Express $28.08",           PALETTE["red"]),
    ("Worst 10% Spend Share",  f"{worst_pct:.1f}%",             PALETTE["amber"]),
    ("Penalty Avg/Shipment",   f"${norm['Penalty_Cost'].mean():,.2f}", PALETTE["orange"]),
    ("Excluded Row %",         "78.5%",                         PALETTE["purple"]),
    ("Avg Rank Shift",         "±2.4 places",                   PALETTE["dark"]),
    ("Largest Rank Gainer",    "Ecom Express ↑3",               PALETTE["green"]),
]
for i, (label, value, color) in enumerate(kpis):
    col = i + 1
    ws1.row_dimensions[4].height = 20
    ws1.row_dimensions[5].height = 36
    ws1.row_dimensions[6].height = 12
    for r in [4, 5, 6]:
        ws1.cell(r, col).fill = fill(color)
    ws1.cell(4, col).value     = label
    ws1.cell(4, col).font      = font(size=8, bold=True, color="FFFFFF")
    ws1.cell(4, col).alignment = align()
    ws1.cell(5, col).value     = value
    ws1.cell(5, col).font      = font(size=11, bold=True, color="FFFFFF")
    ws1.cell(5, col).alignment = align(wrap=True)

# ── Carrier benchmarking table ─────────────────────────────────────────────
ws1.row_dimensions[8].height = 18
ws1.cell(8, 1).value = "▶  CARRIER BENCHMARKING  —  Raw vs Normalized Average Cost Per Shipment"
ws1.cell(8, 1).font  = font(size=12, bold=True, color=PALETTE["navy"])

hdr1 = [
    "Carrier", "Ships", "Avg Raw ($)", "Avg Norm ($)",
    "Δ ($)", "Δ (%)", "Base ($)", "Surcharge ($)", "Penalty ($)",
    "Penalty\nRate", "Rank\nRaw", "Rank\nNorm", "Rank\nShift"
]
write_header(ws1, 9, hdr1, PALETTE["teal"], height=30)

cs = carrier.sort_values("Avg_Normalized_Cost")
for i, (_, r) in enumerate(cs.iterrows()):
    rn  = 10 + i
    bg  = PALETTE["lt_green"] if r["Avg_Normalized_Cost"] == cs["Avg_Normalized_Cost"].min() \
          else PALETTE["lt_red"] if r["Avg_Normalized_Cost"] == cs["Avg_Normalized_Cost"].max() \
          else PALETTE["lt_grey"] if i % 2 == 0 else PALETTE["white"]
    shift = int(r["Rank_Shift"])
    arrow = f"↑{abs(shift)}" if shift > 0 else (f"↓{abs(shift)}" if shift < 0 else "→0")
    vals  = [
        r["Carrier"], int(r["Shipment_Count"]),
        round(r["Avg_Raw_Cost"],2), round(r["Avg_Normalized_Cost"],2),
        round(r["Norm_Change_Per_Ship"],2), f"{r['Norm_Change_Pct']:.1f}%",
        round(r["Avg_Base_Cost"],2), round(r["Avg_Surcharge_Cost"],2),
        round(r["Avg_Penalty_Cost"],2), f"{r['Penalty_Rate_Pct']:.0f}%",
        int(r["Rank_Raw"]), int(r["Rank_Norm"]), arrow,
    ]
    write_row(ws1, rn, vals, bg=bg, row_h=18,
              num_fmt={3:"$#,##0.00",4:"$#,##0.00",5:"$#,##0.00",
                       7:"$#,##0.00",8:"$#,##0.00",9:"$#,##0.00"})
    # colour rank-shift cell
    shift_cell = ws1.cell(rn, 13)
    shift_cell.font = font(bold=True,
                           color=PALETTE["green"] if shift>0 else
                                 PALETTE["red"]   if shift<0 else "5D6D7E")

# ── Category summary ───────────────────────────────────────────────────────
base_row = 10 + len(cs) + 2
ws1.row_dimensions[base_row].height = 18
ws1.cell(base_row, 1).value = "▶  CHARGE CLASSIFICATION — How each category was decided"
ws1.cell(base_row, 1).font  = font(size=12, bold=True, color=PALETTE["navy"])

cat_hdr = ["Category", "Rows", "Unique\nTypes", "Total ($)", "Decision", "Rationale"]
write_header(ws1, base_row+1, cat_hdr, PALETTE["navy"], height=30)

cat_rationale = {
    "BASE":      ("✅ INCLUDE", "Core freight charge — the fundamental cost of moving the parcel."),
    "SURCHARGE": ("✅ INCLUDE", "Structural, recurring costs (fuel, tax, DAS, demand). Unavoidable given delivery geography/carrier policy."),
    "PENALTY":   ("⚠ INCLUDE*","Avoidable charges (weight errors, address fixes, optional signatures). Included but broken out for accountability."),
    "EXCLUDED":  ("❌ EXCLUDE", "Billing artifacts, international taxes, Future Day Pickup templates, generic Adjustments. Not actual per-shipment costs."),
}
cat_order = ["BASE","SURCHARGE","PENALTY","EXCLUDED"]
cat_summ  = (
    df_raw.groupby("Charge_Category")
    .agg(rows=("Charge","count"), types=("Charge Type","nunique"), total=("Charge","sum"))
    .reindex(cat_order)
    .reset_index()
)
for i, (_, r) in enumerate(cat_summ.iterrows()):
    rn  = base_row + 2 + i
    bg  = CAT_COLORS.get(r["Charge_Category"], PALETTE["white"])
    dec, rat = cat_rationale.get(r["Charge_Category"], ("",""))
    write_row(ws1, rn, [r["Charge_Category"], r["rows"], r["types"],
                        round(r["total"],2), dec, rat],
              bg=bg, row_h=26,
              num_fmt={4:"$#,##0.00"})
    ws1.cell(rn, 6).alignment = align(h="left", wrap=True)

# ── Key findings ───────────────────────────────────────────────────────────
fr = base_row + 2 + len(cat_summ) + 2
ws1.row_dimensions[fr].height = 18
ws1.cell(fr, 1).value = "▶  KEY FINDINGS"
ws1.cell(fr, 1).font  = font(size=12, bold=True, color=PALETTE["navy"])

findings = [
    ("F1", PALETTE["lt_blue"],
     "Normalization cuts apparent costs by 36–64% depending on carrier",
     "168/214 rows (78.5%) are excluded billing artifacts. Once stripped, the true shipping cost "
     "picture is dramatically cleaner. FedEx improves the most in absolute delta ($6.25/ship)."),
    ("F2", PALETTE["lt_green"],
     "FedEx cheapest at $17.19/ship · Safe Express most expensive at $28.08/ship (+63%)",
     "Carrier rankings shift after normalization. Ecom Express and DHL gain 3–4 positions "
     "because their raw totals were disproportionately inflated by excluded rows."),
    ("F3", PALETTE["lt_red"],
     "Worst 10% of shipments drive 19.7% of total normalized spend",
     "6 shipments above $30 threshold. Concentrated in Express and Economy service levels. "
     "Penalty charges (address correction, weight surcharges) are the primary cost driver."),
    ("F4", PALETTE["lt_amber"],
     "Penalty charges average $7.79/shipment — 37% of total normalized cost",
     "Economy service level has the highest penalty share (77%). Largest single opportunity: "
     "address correction fees suggest a need for address validation at point of pickup booking."),
    ("F5", PALETTE["lt_purple"],
     "Missing base freight line in 44/46 shipments — dataset is surcharge-only extract",
     "The raw file appears to be a charge-code-level billing extract, not a complete invoice. "
     "True total landed costs require combining this with the base freight rate file."),
]
for i, (fid, bg, title, desc) in enumerate(findings):
    rn = fr + 1 + i
    ws1.row_dimensions[rn].height = 36
    ws1.cell(rn, 1).value     = fid
    ws1.cell(rn, 1).fill      = fill(PALETTE["navy"])
    ws1.cell(rn, 1).font      = font(size=9, bold=True, color="FFFFFF")
    ws1.cell(rn, 1).alignment = align()
    ws1.cell(rn, 1).border    = thin_border()
    ws1.cell(rn, 2).value     = title
    ws1.cell(rn, 2).fill      = fill(bg)
    ws1.cell(rn, 2).font      = font(size=10, bold=True, color=PALETTE["navy"])
    ws1.cell(rn, 2).alignment = align(h="left", wrap=True)
    ws1.cell(rn, 2).border    = thin_border()
    ws1.merge_cells(start_row=rn, start_column=3, end_row=rn, end_column=13)
    ws1.cell(rn, 3).value     = desc
    ws1.cell(rn, 3).fill      = fill(bg)
    ws1.cell(rn, 3).font      = font(size=9, color="1C2833")
    ws1.cell(rn, 3).alignment = align(h="left", wrap=True)
    ws1.cell(rn, 3).border    = thin_border()

set_col_widths(ws1, {
    "A":18,"B":14,"C":16,"D":18,"E":13,"F":11,
    "G":13,"H":15,"I":13,"J":11,"K":10,"L":10,"M":50,
})


# ─────────────────────────────────────────────────────────────────────────────
# SHEET 2 — RAW DATA & AUDIT
# ─────────────────────────────────────────────────────────────────────────────
ws2 = wb.create_sheet("2. Raw Data & Audit")
ws2.sheet_view.showGridLines = False
ws2.freeze_panes = "A3"

title_bar(ws2, 1,
          "RAW DATA WITH TAXONOMY AUDIT — Every charge line colour-coded by category",
          PALETTE["teal"], 11)

hdr2 = ["Tracking Number","Carrier","Service\nLevel","Zone","Weight","Charge Type",
        "Charge ($)","Category","Reason","Zone\nClean","Weight\nClean","Pickup Zip"]
write_header(ws2, 2, hdr2, PALETTE["navy"], height=30, size=9)

# Prepare
df_raw["_zone_clean"] = (
    df_raw["Zones"].astype(str).str.replace("Zone ","",regex=False).str.strip()
)
df_raw["_zone_clean"] = pd.to_numeric(df_raw["_zone_clean"], errors="coerce")
df_raw["_weight_clean"] = (
    df_raw["Weight (lbs)"].astype(str).str.replace(" lbs","",regex=False).str.strip()
)
df_raw["_weight_clean"] = pd.to_numeric(df_raw["_weight_clean"], errors="coerce")

for i, (_, r) in enumerate(df_raw.iterrows()):
    rn = 3 + i
    bg = CAT_COLORS.get(r["Charge_Category"], PALETTE["white"])
    write_row(ws2, rn,
              [r["Tracking Number"], r["Carrier Name"], r["Service Level"],
               str(r["Zones"]), str(r["Weight (lbs)"]), r["Charge Type"],
               r["Charge"], r["Charge_Category"], r["Classification_Reason"],
               r["_zone_clean"], r["_weight_clean"], r["Pickup Zipcode"]],
              bg=bg, row_h=14,
              num_fmt={7:"$#,##0.00"})

# Legend
lr = 3 + len(df_raw) + 2
ws2.cell(lr, 1, "LEGEND").font = font(bold=True)
for j, (cat, color) in enumerate(CAT_COLORS.items()):
    ws2.cell(lr+j+1, 1, f"  {cat}").fill = fill(color)
    ws2.cell(lr+j+1, 1).font = font(bold=True)
    ws2.cell(lr+j+1, 1).border = thin_border()

set_col_widths(ws2, {
    "A":22,"B":16,"C":12,"D":8,"E":10,
    "F":40,"G":12,"H":12,"I":55,"J":8,"K":10,"L":13,
})


# ─────────────────────────────────────────────────────────────────────────────
# SHEET 3 — CHARGE TAXONOMY
# ─────────────────────────────────────────────────────────────────────────────
ws3 = wb.create_sheet("3. Charge Taxonomy")
ws3.sheet_view.showGridLines = False
ws3.freeze_panes = "A3"

title_bar(ws3, 1,
          "CHARGE TYPE TAXONOMY — Classification of every charge type in the dataset",
          PALETTE["navy"], 7)

hdr3 = ["Charge Type","Category","Decision","Rationale","Count","Total ($)","Avg ($)"]
write_header(ws3, 2, hdr3, PALETTE["teal"], height=26, size=9)

dec_map = {"BASE":"✅","SURCHARGE":"✅","PENALTY":"⚠","EXCLUDED":"❌"}
rat_map = {
    "BASE":      "Core freight cost — always include",
    "SURCHARGE": "Structural / unavoidable — include",
    "PENALTY":   "Avoidable but actual spend — include (flagged)",
    "EXCLUDED":  "Billing artifact / not per-shipment — exclude",
}
for i, (_, r) in enumerate(charge_contrib.iterrows()):
    rn = 3 + i
    bg = CAT_COLORS.get(r["Charge_Category"], PALETTE["white"])
    write_row(ws3, rn,
              [r["Charge Type"], r["Charge_Category"],
               dec_map.get(r["Charge_Category"],""),
               rat_map.get(r["Charge_Category"],""),
               r["Count"], round(r["Total"],2), round(r["Avg"],2)],
              bg=bg, row_h=14,
              num_fmt={6:"$#,##0.00",7:"$#,##0.00"})
    ws3.cell(rn, 1).alignment = align(h="left", wrap=True)
    ws3.cell(rn, 4).alignment = align(h="left", wrap=True)

set_col_widths(ws3, {"A":52,"B":12,"C":10,"D":44,"E":8,"F":12,"G":10})


# ─────────────────────────────────────────────────────────────────────────────
# SHEET 4 — NORMALIZED SHIPMENTS
# ─────────────────────────────────────────────────────────────────────────────
ws4 = wb.create_sheet("4. Normalized Shipments")
ws4.sheet_view.showGridLines = False
ws4.freeze_panes = "A4"

title_bar(ws4, 1,
          "NORMALIZED SHIPMENTS — One row per shipment, all included charges aggregated",
          PALETTE["green"], 14)
ws4.row_dimensions[2].height = 20
for c in range(1, 15):
    ws4.cell(2, c).fill = fill(PALETTE["lt_green"])
ws4.merge_cells(start_row=2, start_column=1, end_row=2, end_column=14)
ws4.cell(2, 1).value = (
    "⚠  Normalized Cost = BASE + SURCHARGE + PENALTY.  "
    "Red rows = Worst 10% (≥ 90th pct threshold $" + f"{threshold_90:.2f})."
    "  Heat-map on Normalized Cost column (green=low, red=high)."
)
ws4.cell(2, 1).font = font(size=9, italic=True)
ws4.cell(2, 1).alignment = align(h="left", wrap=True)

hdr4 = [
    "Tracking Number","Carrier","Service\nLevel","Zone","Weight\n(lbs)",
    "Delivery Date","Base\nCost ($)","Surcharge\n($)","Penalty\n($)",
    "Normalized\nCost ($)","Raw Total\n($)","Δ Excl\n($)",
    "Penalty Types","# Lines",
]
write_header(ws4, 3, hdr4, PALETTE["green"], height=32, size=9)

disp = norm.sort_values("Normalized_Cost", ascending=False)
for i, (_, r) in enumerate(disp.iterrows()):
    rn     = 4 + i
    is_w10 = r["Normalized_Cost"] >= threshold_90
    bg     = PALETTE["lt_red"] if is_w10 else (PALETTE["lt_green"] if i%2==0 else PALETTE["white"])
    write_row(ws4, rn,
              [r["Tracking_Number"], r["Carrier"], r["Service_Level"],
               f"Zone {int(r['Zone'])}" if pd.notna(r["Zone"]) else "",
               r["Weight_lbs"], str(r["Delivery_Date"])[:10],
               round(r["Base_Cost"],2), round(r["Surcharge_Cost"],2),
               round(r["Penalty_Cost"],2), round(r["Normalized_Cost"],2),
               round(r["Raw_Total_Cost"],2), round(r["Normalization_Delta"],2),
               str(r["Penalty_Types"]) if pd.notna(r["Penalty_Types"]) else "",
               int(r["Num_Charge_Types"]) if pd.notna(r["Num_Charge_Types"]) else 0],
              bg=bg, row_h=15,
              num_fmt={7:"$#,##0.00",8:"$#,##0.00",9:"$#,##0.00",
                       10:"$#,##0.00",11:"$#,##0.00",12:"$#,##0.00"})
    if is_w10:
        ws4.cell(rn, 10).font = font(bold=True, color=PALETTE["red"])

# Conditional formatting — heat map on normalized cost column J (col 10)
ws4.conditional_formatting.add(
    f"J4:J{4+len(norm)-1}",
    ColorScaleRule(
        start_type="min",  start_color="63BE7B",
        mid_type="percentile", mid_value=50, mid_color="FFEB84",
        end_type="max",    end_color="F8696B",
    ),
)

# Totals row
tr = 4 + len(norm)
ws4.row_dimensions[tr].height = 20
for col, val in [(1,"TOTALS"), (7,round(norm["Base_Cost"].sum(),2)),
                 (8,round(norm["Surcharge_Cost"].sum(),2)),
                 (9,round(norm["Penalty_Cost"].sum(),2)),
                 (10,round(total_spend,2))]:
    c = ws4.cell(tr, col, val)
    c.fill = fill(PALETTE["navy"])
    c.font = font(bold=True, color="FFFFFF")
    c.alignment = align()
    c.border = thin_border()

set_col_widths(ws4, {
    "A":22,"B":16,"C":13,"D":8,"E":10,"F":13,
    "G":13,"H":13,"I":12,"J":18,"K":13,"L":12,"M":40,"N":8,
})


# ─────────────────────────────────────────────────────────────────────────────
# SHEET 5 — CARRIER ANALYSIS
# ─────────────────────────────────────────────────────────────────────────────
ws5 = wb.create_sheet("5. Carrier Analysis")
ws5.sheet_view.showGridLines = False

title_bar(ws5, 1,
          "CARRIER, ZONE & SERVICE LEVEL ANALYSIS — Full Benchmarking Deep Dive",
          PALETTE["orange"], 13)

# Narrative
ws5.row_dimensions[2].height = 32
for c in range(1, 14):
    ws5.cell(2, c).fill = fill(PALETTE["lt_amber"])
ws5.merge_cells(start_row=2, start_column=1, end_row=2, end_column=13)
ws5.cell(2, 1).value = (
    "Normalization removes billing artifacts, reducing apparent costs by 36–64%. "
    "Carrier rankings shift significantly: Ecom Express and DHL gain 3–4 places because "
    "their raw totals were inflated by more excluded rows. FedEx remains cheapest; Safe Express remains most expensive."
)
ws5.cell(2, 1).font = font(size=9, italic=True)
ws5.cell(2, 1).alignment = align(h="left", wrap=True)

# Carrier table
ws5.row_dimensions[3].height = 18
ws5.cell(3, 1).value = "▶  CARRIER COMPARISON"
ws5.cell(3, 1).font  = font(size=12, bold=True, color=PALETTE["navy"])

hdr5 = [
    "Carrier","Ships","Avg Raw\n($)","Avg Norm\n($)",
    "Δ/Ship\n($)","Δ (%)","Avg Base\n($)","Avg Surch\n($)","Avg Penalty\n($)",
    "Penalty\nRate","Rank\nRaw","Rank\nNorm","Rank\nShift",
]
write_header(ws5, 4, hdr5, PALETTE["orange"], height=32, size=9)

cs = carrier.sort_values("Avg_Normalized_Cost")
alt_colors = [PALETTE["lt_green"],PALETTE["lt_blue"],PALETTE["white"],
              PALETTE["lt_amber"],PALETTE["lt_grey"],PALETTE["lt_blue"],
              PALETTE["white"],PALETTE["lt_green"],PALETTE["lt_red"]]
for i, (_, r) in enumerate(cs.iterrows()):
    rn     = 5 + i
    shift  = int(r["Rank_Shift"])
    arrow  = f"↑{abs(shift)}" if shift>0 else (f"↓{abs(shift)}" if shift<0 else "→0")
    write_row(ws5, rn,
              [r["Carrier"], int(r["Shipment_Count"]),
               round(r["Avg_Raw_Cost"],2), round(r["Avg_Normalized_Cost"],2),
               round(r["Norm_Change_Per_Ship"],2), f"{r['Norm_Change_Pct']:.1f}%",
               round(r["Avg_Base_Cost"],2), round(r["Avg_Surcharge_Cost"],2),
               round(r["Avg_Penalty_Cost"],2), f"{r['Penalty_Rate_Pct']:.0f}%",
               int(r["Rank_Raw"]), int(r["Rank_Norm"]), arrow],
              bg=alt_colors[i], row_h=18,
              num_fmt={3:"$#,##0.00",4:"$#,##0.00",5:"$#,##0.00",
                       7:"$#,##0.00",8:"$#,##0.00",9:"$#,##0.00"})
    sc = ws5.cell(rn, 13)
    sc.font = font(bold=True,
                   color=PALETTE["green"] if shift>0 else
                         PALETTE["red"]   if shift<0 else "5D6D7E")

# Zone table
zr = 5 + len(cs) + 2
ws5.row_dimensions[zr].height = 18
ws5.cell(zr, 1).value = "▶  ZONE ANALYSIS"
ws5.cell(zr, 1).font  = font(size=12, bold=True, color=PALETTE["navy"])
hdr_z = ["Zone","Ships","Avg Norm ($)","Avg Raw ($)","Total Spend ($)",
          "Avg Base ($)","Avg Surch ($)","Avg Penalty ($)","Penalty Rate"]
write_header(ws5, zr+1, hdr_z, PALETTE["teal"], height=26, size=9)
for i, (_, r) in enumerate(zone.iterrows()):
    rn = zr + 2 + i
    bg = PALETTE["lt_blue"] if i%2==0 else PALETTE["white"]
    write_row(ws5, rn,
              [f"Zone {int(r['Zone'])}" if pd.notna(r["Zone"]) and r["Zone"]>0 else "Unknown",
               int(r["Shipments"]),
               round(r["Avg_Norm_Cost"],2), round(r["Avg_Raw_Cost"],2),
               round(r["Total_Spend"],2), round(r["Avg_Base"],2),
               round(r["Avg_Surcharge"],2), round(r["Avg_Penalty"],2),
               f"{r['Penalty_Rate']:.0f}%"],
              bg=bg, row_h=16,
              num_fmt={3:"$#,##0.00",4:"$#,##0.00",5:"$#,##0.00",
                       6:"$#,##0.00",7:"$#,##0.00",8:"$#,##0.00"})

# Service level table
sr = zr + 2 + len(zone) + 2
ws5.row_dimensions[sr].height = 18
ws5.cell(sr, 1).value = "▶  SERVICE LEVEL ANALYSIS"
ws5.cell(sr, 1).font  = font(size=12, bold=True, color=PALETTE["navy"])
hdr_sv = ["Service Level","Ships","Avg Norm ($)","Avg Base ($)","Avg Surch ($)",
          "Avg Penalty ($)","Penalty Share %"]
write_header(ws5, sr+1, hdr_sv, PALETTE["teal"], height=26, size=9)
for i, (_, r) in enumerate(svc.iterrows()):
    rn       = sr + 2 + i
    pen_sh   = r["Avg_Penalty"]/r["Avg_Norm_Cost"]*100 if r["Avg_Norm_Cost"]>0 else 0
    bg       = PALETTE["lt_amber"] if pen_sh > 40 else (PALETTE["lt_blue"] if i%2==0 else PALETTE["white"])
    write_row(ws5, rn,
              [r["Service_Level"], int(r["Shipments"]),
               round(r["Avg_Norm_Cost"],2), round(r["Avg_Base"],2),
               round(r["Avg_Surcharge"],2), round(r["Avg_Penalty"],2),
               f"{pen_sh:.0f}%"],
              bg=bg, row_h=16,
              num_fmt={3:"$#,##0.00",4:"$#,##0.00",5:"$#,##0.00",6:"$#,##0.00"})

set_col_widths(ws5, {
    "A":18,"B":8,"C":14,"D":14,"E":13,"F":11,
    "G":13,"H":13,"I":13,"J":11,"K":10,"L":10,"M":10,
})


# ─────────────────────────────────────────────────────────────────────────────
# SHEET 6 — WORST 10% ANALYSIS
# ─────────────────────────────────────────────────────────────────────────────
ws6 = wb.create_sheet("6. Worst 10% Analysis")
ws6.sheet_view.showGridLines = False
ws6.freeze_panes = "A5"

title_bar(ws6, 1,
          f"WORST 10% SHIPMENTS — Normalized Cost ≥ ${threshold_90:.2f}  (90th percentile)",
          PALETTE["red"], 12)

# KPIs
kpis6 = [
    ("Threshold ($)",           f"${threshold_90:.2f}"),
    ("Worst 10% Count",         str(len(worst))),
    ("Their Total Spend",       f"${worst_spend:,.2f}"),
    ("% of All Spend",          f"{worst_pct:.1f}%"),
    ("Avg Cost — Worst 10%",    f"${worst['Normalized_Cost'].mean():,.2f}"),
    ("Avg Cost — Other 90%",    f"${norm[norm['Normalized_Cost']<threshold_90]['Normalized_Cost'].mean():,.2f}"),
]
for i, (lab, val) in enumerate(kpis6):
    col = i * 2 + 1
    ws6.row_dimensions[2].height = 20
    ws6.row_dimensions[3].height = 32
    for r in [2, 3]:
        for c in range(col, col+2):
            if c <= 12:
                ws6.cell(r, c).fill = fill(PALETTE["red"])
    if col+1 <= 12:
        ws6.merge_cells(start_row=2, start_column=col, end_row=2, end_column=col+1)
        ws6.merge_cells(start_row=3, start_column=col, end_row=3, end_column=col+1)
    ws6.cell(2, col).value     = lab
    ws6.cell(2, col).font      = font(size=8, bold=True, color="FFFFFF")
    ws6.cell(2, col).alignment = align()
    ws6.cell(3, col).value     = val
    ws6.cell(3, col).font      = font(size=13, bold=True, color="FFFFFF")
    ws6.cell(3, col).alignment = align()

# Context note
ws6.row_dimensions[4].height = 30
for c in range(1, 13):
    ws6.cell(4, c).fill = fill(PALETTE["lt_red"])
ws6.merge_cells(start_row=4, start_column=1, end_row=4, end_column=12)
ws6.cell(4, 1).value = (
    "📌  These shipments represent the top-cost outliers. Elevated cost is driven by PENALTY charges "
    "(address corrections, weight overages, signature fees) and SURCHARGE accumulation on Express/Economy services. "
    "Fixing address validation and weight declaration processes could eliminate most of this excess spend."
)
ws6.cell(4, 1).font = font(size=9, italic=True)
ws6.cell(4, 1).alignment = align(h="left", wrap=True)

# Detail table
hdr6 = ["Tracking Number","Carrier","Service\nLevel","Zone","Weight\n(lbs)",
         "Delivery Date","Base ($)","Surch ($)","Penalty ($)",
         "Norm Cost ($)","% Total\nSpend","Penalty Types"]
write_header(ws6, 5, hdr6, PALETTE["red"], height=30, size=9)

for i, (_, r) in enumerate(worst.sort_values("Normalized_Cost", ascending=False).iterrows()):
    rn  = 6 + i
    pct = r["Normalized_Cost"] / total_spend * 100
    write_row(ws6, rn,
              [r["Tracking_Number"], r["Carrier"], r["Service_Level"],
               f"Zone {int(r['Zone'])}" if pd.notna(r["Zone"]) else "",
               r["Weight_lbs"], str(r["Delivery_Date"])[:10],
               round(r["Base_Cost"],2), round(r["Surcharge_Cost"],2),
               round(r["Penalty_Cost"],2), round(r["Normalized_Cost"],2),
               f"{pct:.1f}%",
               str(r["Penalty_Types"]) if pd.notna(r["Penalty_Types"]) else "None"],
              bg=PALETTE["lt_red"], row_h=20,
              num_fmt={7:"$#,##0.00",8:"$#,##0.00",9:"$#,##0.00",10:"$#,##0.00"})
    ws6.cell(rn, 10).font = font(bold=True, color=PALETTE["red"])

# Concentration sub-tables
cr = 6 + len(worst) + 2
ws6.row_dimensions[cr].height = 18
ws6.cell(cr, 1).value = "▶  CONCENTRATION ANALYSIS — Are the worst 10% clustered?"
ws6.cell(cr, 1).font  = font(size=12, bold=True, color=PALETTE["red"])

for offset, (col_start, col_label, dim, values) in enumerate([
    (1,  "By Carrier",       "Carrier",       worst["Carrier"].value_counts()),
    (5,  "By Zone",          "Zone",          worst["Zone"].value_counts()),
    (9,  "By Service Level", "Service Level", worst["Service_Level"].value_counts()),
]):
    ws6.cell(cr+1, col_start).value = col_label
    ws6.cell(cr+1, col_start).font  = font(bold=True, color=PALETTE["navy"])
    ws6.cell(cr+1, col_start).fill  = fill(PALETTE["lt_blue"])
    ws6.cell(cr+1, col_start).border= thin_border()
    ws6.cell(cr+1, col_start+1).value = "# Ships"
    ws6.cell(cr+1, col_start+1).font  = font(bold=True)
    ws6.cell(cr+1, col_start+1).fill  = fill(PALETTE["lt_blue"])
    ws6.cell(cr+1, col_start+1).border= thin_border()
    ws6.cell(cr+1, col_start+2).value = "% of W10"
    ws6.cell(cr+1, col_start+2).font  = font(bold=True)
    ws6.cell(cr+1, col_start+2).fill  = fill(PALETTE["lt_blue"])
    ws6.cell(cr+1, col_start+2).border= thin_border()
    for j, (val, cnt) in enumerate(values.items()):
        r = cr + 2 + j
        lbl = f"Zone {int(val)}" if dim == "Zone" and pd.notna(val) else val
        for c_off, v in enumerate([lbl, int(cnt), f"{cnt/len(worst)*100:.0f}%"]):
            cell = ws6.cell(r, col_start+c_off, v)
            cell.font   = font(size=9)
            cell.border = thin_border()
            cell.alignment = align()

set_col_widths(ws6, {
    "A":22,"B":16,"C":13,"D":8,"E":10,"F":13,
    "G":12,"H":12,"I":12,"J":16,"K":11,"L":40,
})


# ─────────────────────────────────────────────────────────────────────────────
# SHEET 7 — ASSUMPTIONS & METHODOLOGY
# ─────────────────────────────────────────────────────────────────────────────
ws7 = wb.create_sheet("7. Assumptions & Methodology")
ws7.sheet_view.showGridLines = False

title_bar(ws7, 1,
          "METHODOLOGY, ASSUMPTIONS & EDGE CASES — Full audit trail for the normalization model",
          PALETTE["purple"], 6)

# 7-step methodology
ws7.row_dimensions[2].height = 18
ws7.cell(2, 1).value = "📋  NORMALIZATION METHODOLOGY — 7 Steps"
ws7.cell(2, 1).font  = font(size=12, bold=True, color=PALETTE["purple"])

steps = [
    ("Step 1", "Data Ingestion",
     "Load raw 214-row charge-line file (long format — one charge per row). "
     "Identify sheet structure, column types, and overall record count."),
    ("Step 2", "Zone & Weight Normalization",
     "Standardize zone encoding: 'Zone 6' text format stripped to integer 6. "
     "Weight encoding: '4 lbs' string stripped to numeric 4. "
     "Rows with non-standard values flagged but retained."),
    ("Step 3", "Charge Taxonomy",
     "Apply rule-based classifier to every unique charge type. "
     "Output: BASE / SURCHARGE / PENALTY / EXCLUDED category + human-readable reason. "
     "See Sheet 3 for the full taxonomy table."),
    ("Step 4", "Inclusion Filtering",
     "Keep rows where Charge_Category in [BASE, SURCHARGE, PENALTY]. "
     "Exclude rows where Charge_Category = EXCLUDED. "
     "168 rows excluded (78.5%); 46 rows retained."),
    ("Step 5", "Shipment Aggregation",
     "Group by Tracking Number. Sum all included charge rows per shipment. "
     "Decompose into Base / Surcharge / Penalty buckets. "
     "Result: 46 normalized shipment rows."),
    ("Step 6", "Carrier Benchmarking",
     "Compute carrier-level average Normalized Cost and average Raw Total Cost. "
     "Compute rank positions under both cost measures. "
     "Rank shift = Raw rank minus Normalized rank (positive = improved)."),
    ("Step 7", "Worst-10% Identification",
     "Compute 90th percentile of Normalized Cost across all 46 shipments. "
     "Tag shipments at or above threshold as worst 10%. "
     "Analyse concentration by carrier, zone, service level, and penalty type."),
]
for i, (sid, stitle, sdesc) in enumerate(steps):
    rn = 3 + i
    ws7.row_dimensions[rn].height = 36
    ws7.cell(rn, 1, sid).fill       = fill(PALETTE["purple"])
    ws7.cell(rn, 1).font            = font(size=9, bold=True, color="FFFFFF")
    ws7.cell(rn, 1).alignment       = align()
    ws7.cell(rn, 1).border          = thin_border()
    ws7.cell(rn, 2, stitle).fill    = fill(PALETTE["lt_purple"])
    ws7.cell(rn, 2).font            = font(size=10, bold=True, color=PALETTE["purple"])
    ws7.cell(rn, 2).alignment       = align(h="left", wrap=True)
    ws7.cell(rn, 2).border          = thin_border()
    ws7.merge_cells(start_row=rn, start_column=3, end_row=rn, end_column=6)
    ws7.cell(rn, 3, sdesc).fill     = fill(PALETTE["lt_purple"])
    ws7.cell(rn, 3).font            = font(size=9)
    ws7.cell(rn, 3).alignment       = align(h="left", wrap=True)
    ws7.cell(rn, 3).border          = thin_border()

# Assumptions
ar = 3 + len(steps) + 2
ws7.row_dimensions[ar].height = 18
ws7.cell(ar, 1).value = "📋  ASSUMPTIONS & EDGE CASES — 10 Documented Decisions"
ws7.cell(ar, 1).font  = font(size=12, bold=True, color=PALETTE["purple"])

hdr_a = ["ID","Area","Assumption","Edge Case / Handling"]
write_header(ws7, ar+1, hdr_a, PALETTE["purple"], height=24, size=9)

assumptions = [
    ("A1","Standard weight",
     "All shipments should be 4 lbs per problem spec.",
     f"45 rows have non-4-lb weights (5-12 lbs). Treated as data entry anomalies. "
     "Retained at recorded weight; normalization does not re-price them."),
    ("A2","Zone format",
     "Two zone encoding formats exist: 'Zone X' text vs bare integer.",
     "Rows 0-19 use 'Zone X' format; rows 20+ use bare integers (1-5). "
     "Normalized via regex strip. Zone 6 present in rows 0-19 — retained as-is; "
     "may indicate extended zone or data error."),
    ("A3","Future delivery dates",
     "Some dates extend to 2028-2032, well beyond any realistic invoice period.",
     f"86 rows have dates post-2025. These correspond exactly to Future Day Pickup template "
     "entries — all excluded. Temporal analysis limited to plausible 2023-2025 dates."),
    ("A4","Billing Adjustment exclusion",
     "Weekly 'Billing Adjustment for w/e MM/DD/YYYY' rows excluded.",
     "23 rows. Each maps to a calendar week-end date, not a delivery event. "
     "Including them would double-count negotiated billing corrections."),
    ("A5","Future Day Pickup exclusion",
     "108 'Future Day Pickup - ...' variant rows excluded.",
     "These are carrier tariff catalog template lines, not actual incurred charges. "
     "They cycle through the same tracking numbers across all carriers. "
     "Including them inflates costs by ~$2,700 with no basis in actual delivery activity."),
    ("A6","Adjustment exclusion",
     "'Adjustment' and close variants excluded.",
     "Generic adjustments are net billing corrections, not standalone shipping costs. "
     "Including them risks double-counting (adjusting an already-included surcharge)."),
    ("A7","Foreign taxes excluded",
     "International taxes (Australia GST, Canada GST, BC PST, brokerage) excluded.",
     "The business context is US domestic shipments. These rows appear from a "
     "mixed/international carrier feed. Retaining them would inflate costs unfairly "
     "for carriers that happen to carry these rows in the extract."),
    ("A8","Penalties included but flagged",
     "Penalty charges (address correction, weight overages, signature) are included in normalized cost.",
     "Although avoidable, they represent actual cash paid. Included in normalized cost "
     "but decomposed separately so the business can track avoidable vs unavoidable spend."),
    ("A9","Long-format invoice structure",
     "The dataset is in long format (one charge-line per row), not shipment level.",
     "Normalization aggregates all included charge lines per Tracking Number. "
     "Tracking numbers appearing only in excluded rows contribute $0 to normalized spend. "
     "Only 2 shipments have a BASE (Freight/Base Rate) line; 44/46 are surcharge-only."),
    ("A10","Currency (USD)",
     "All charges assumed to be in USD ($).",
     "No currency column exists. All zip codes are US-based (NYC, Chicago, LA, SF etc.) "
     "and charge magnitudes ($5-35) match US domestic parcel rates. USD confirmed throughout. "
     "Foreign tax rows excluded; no FX conversion required."),
]
for i, (aid, area, stmt, edge) in enumerate(assumptions):
    rn = ar + 2 + i
    ws7.row_dimensions[rn].height = 44
    bg = PALETTE["lt_blue"] if i%2==0 else PALETTE["white"]
    ws7.cell(rn, 1, aid).fill       = fill(PALETTE["purple"])
    ws7.cell(rn, 1).font            = font(size=9, bold=True, color="FFFFFF")
    ws7.cell(rn, 1).alignment       = align()
    ws7.cell(rn, 1).border          = thin_border()
    ws7.cell(rn, 2, area).fill      = fill(PALETTE["lt_purple"])
    ws7.cell(rn, 2).font            = font(size=9, bold=True, color=PALETTE["purple"])
    ws7.cell(rn, 2).alignment       = align(h="left", wrap=True)
    ws7.cell(rn, 2).border          = thin_border()
    ws7.cell(rn, 3, stmt).fill      = fill(bg)
    ws7.cell(rn, 3).font            = font(size=9)
    ws7.cell(rn, 3).alignment       = align(h="left", wrap=True)
    ws7.cell(rn, 3).border          = thin_border()
    ws7.merge_cells(start_row=rn, start_column=4, end_row=rn, end_column=6)
    ws7.cell(rn, 4, edge).fill      = fill(bg)
    ws7.cell(rn, 4).font            = font(size=9, italic=True, color="5D6D7E")
    ws7.cell(rn, 4).alignment       = align(h="left", wrap=True)
    ws7.cell(rn, 4).border          = thin_border()

set_col_widths(ws7, {"A":8,"B":26,"C":50,"D":22,"E":20,"F":22})


# ─────────────────────────────────────────────────────────────────────────────
# SHEET 8 — DATA QUALITY REPORT
# ─────────────────────────────────────────────────────────────────────────────
ws8 = wb.create_sheet("8. Data Quality Report")
ws8.sheet_view.showGridLines = False

title_bar(ws8, 1,
          "DATA QUALITY REPORT — Issues identified in raw dataset with handling decisions",
          PALETTE["dark"], 8)

hdr8 = ["Issue ID","Severity","Issue","Affected\nRows","% of\nTotal","Description","Handling"]
write_header(ws8, 2, hdr8, PALETTE["dark"], height=28, size=9)

dq_issues = [
    ("DQ-01","HIGH",   "Zone Format Inconsistency",
     20, "9.3%",
     "Rows 0-19 use 'Zone X' text format; rows 20+ use bare integers 1-5.",
     "Normalized via regex strip to integer. Handled without data loss. "
     "Zone 6 (outside 1-5 range) retained — may be an extended zone."),
    ("DQ-02","MEDIUM", "Non-Standard Weights",
     45, "21.0%",
     "Spec states all shipments are 4 lbs. 45 rows show weights 5-12 lbs.",
     "Retained at recorded weight. No re-pricing applied. Flagged in normalized table. "
     "Recommend back-check with carrier invoices."),
    ("DQ-03","HIGH",   "Future Delivery Dates (post-2025)",
     86, "40.2%",
     "Delivery dates extend to 2032 — impossible for a current-period invoice file.",
     "These rows correspond exactly to Future Day Pickup template entries (all excluded). "
     "Valid plausible dates: 2023-2025 only."),
    ("DQ-04","HIGH",   "Duplicate Tracking Numbers",
     108,"varies",
     "Multiple rows share the same tracking number with different charge types.",
     "Expected behaviour in long-format invoice data. "
     "Handled by groupby aggregation in normalization step."),
    ("DQ-05","LOW",    "Weight Charge Name Variants",
     4,  "1.9%",
     "'Addl. Handling Weight', 'Additional weight charge', 'AHS - Weight', "
     "'Additional Weight Charge' — four names for the same concept.",
     "All mapped to PENALTY via substring matching. "
     "Recommend carrier-side charge-code standardization."),
    ("DQ-06","MEDIUM", "International Charges in India Dataset",
     12, "5.6%",
     "Charges like Australia GST, Canada GST, British Columbia PST appear in an "
     "US domestic carrier invoice file.",
     "All excluded as foreign/irrelevant taxes. Likely from a mixed international "
     "billing extract. Recommend filtering by country at data source."),
    ("DQ-07","MEDIUM", "Missing Base Freight Line",
     44, "95.7%",
     "Only 2/46 shipments have a 'Base Rate' or 'Freight' charge line. "
     "The other 44 have only surcharge/penalty/excluded lines.",
     "Dataset appears to be a surcharge-code-level extract, not a complete invoice. "
     "True total landed costs require combining with a separate base-rate file. "
     "Analysis is valid for surcharge/penalty comparison; base cost comparison is limited."),
]
sev_bg  = {"HIGH":PALETTE["lt_red"],"MEDIUM":PALETTE["lt_amber"],"LOW":PALETTE["lt_green"]}
sev_col = {"HIGH":PALETTE["red"],   "MEDIUM":PALETTE["amber"],   "LOW":PALETTE["green"]}

for i, (iid, sev, iss, rows, pct, desc, handling) in enumerate(dq_issues):
    rn = 3 + i
    ws8.row_dimensions[rn].height = 44
    bg = sev_bg.get(sev, PALETTE["white"])
    ws8.cell(rn, 1, iid).font      = font(bold=True, size=9)
    ws8.cell(rn, 1).alignment      = align()
    ws8.cell(rn, 1).fill           = fill(bg)
    ws8.cell(rn, 1).border         = thin_border()
    ws8.cell(rn, 2, sev).font      = font(bold=True, size=9, color=sev_col.get(sev,"000000"))
    ws8.cell(rn, 2).alignment      = align()
    ws8.cell(rn, 2).fill           = fill(bg)
    ws8.cell(rn, 2).border         = thin_border()
    ws8.cell(rn, 3, iss).font      = font(bold=True, size=9)
    ws8.cell(rn, 3).alignment      = align(h="left", wrap=True)
    ws8.cell(rn, 3).fill           = fill(bg)
    ws8.cell(rn, 3).border         = thin_border()
    ws8.cell(rn, 4, rows).font     = font(size=9)
    ws8.cell(rn, 4).alignment      = align()
    ws8.cell(rn, 4).fill           = fill(bg)
    ws8.cell(rn, 4).border         = thin_border()
    ws8.cell(rn, 5, pct).font      = font(size=9)
    ws8.cell(rn, 5).alignment      = align()
    ws8.cell(rn, 5).fill           = fill(bg)
    ws8.cell(rn, 5).border         = thin_border()
    ws8.cell(rn, 6, desc).font     = font(size=9, italic=True, color="5D6D7E")
    ws8.cell(rn, 6).alignment      = align(h="left", wrap=True)
    ws8.cell(rn, 6).fill           = fill(bg)
    ws8.cell(rn, 6).border         = thin_border()
    ws8.cell(rn, 7, handling).font = font(size=9)
    ws8.cell(rn, 7).alignment      = align(h="left", wrap=True)
    ws8.cell(rn, 7).fill           = fill(bg)
    ws8.cell(rn, 7).border         = thin_border()

set_col_widths(ws8, {"A":10,"B":10,"C":32,"D":10,"E":9,"F":52,"G":52})


# =============================================================================
# SAVE WORKBOOK
# =============================================================================
OUT_PATH = OUT_DIR / "FJ_Shipment_Cost_Model.xlsx"
wb.save(OUT_PATH)
print(f"\n✅  Workbook saved: {OUT_PATH}")
print("    Sheets: " + " | ".join([ws.title for ws in wb.worksheets]))
