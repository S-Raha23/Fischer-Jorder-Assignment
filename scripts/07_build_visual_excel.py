"""
Visual-first Excel — large charts, clean design, minimal text.
Output: FJ_Shipment_Cost_Model.xlsx
"""
import sys
from pathlib import Path
import pandas as pd
import numpy as np

sys.path.insert(0, str(Path(__file__).resolve().parent))
from charge_taxonomy_fn import classify_charge

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, GradientFill
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import ColorScaleRule, DataBarRule
from openpyxl.chart import BarChart, Reference, LineChart
from openpyxl.chart.series import SeriesLabel
from openpyxl.chart.marker import Marker
from openpyxl.chart.layout import Layout
from openpyxl.drawing.spreadsheet_drawing import TwoCellAnchor, AnchorMarker

BASE_DIR = Path(__file__).resolve().parent.parent
OUT_DIR  = BASE_DIR / "outputs"

# ── load data ─────────────────────────────────────────────────────────────────
norm    = pd.read_csv(OUT_DIR / "normalized_shipments.csv", parse_dates=["Delivery_Date"])
carrier = pd.read_csv(OUT_DIR / "carrier_comparison.csv")
zone    = pd.read_csv(OUT_DIR / "zone_analysis.csv")
svc     = pd.read_csv(OUT_DIR / "service_level_analysis.csv")
worst   = pd.read_csv(OUT_DIR / "worst_10pct_shipments.csv")
df_raw  = pd.read_excel(BASE_DIR / "data" / "FJ_Assignment.xlsx",
                         sheet_name="FJ Assignment - Sheet1")
df_raw[["Cat","Reason"]] = df_raw["Charge Type"].apply(
    lambda x: pd.Series(classify_charge(x))
)

total_spend  = norm["Normalized_Cost"].sum()
worst_spend  = worst["Normalized_Cost"].sum()
p90          = norm["Normalized_Cost"].quantile(0.90)
cs           = carrier.sort_values("Avg_Normalized_Cost").reset_index(drop=True)

# ── colour palette ─────────────────────────────────────────────────────────────
C = {
    "navy":    "1A3A5C",
    "teal":    "0D7A8A",
    "green":   "1E8449",
    "red":     "C0392B",
    "orange":  "D35400",
    "purple":  "7D3C98",
    "amber":   "D4AC0D",
    "slate":   "2C3E50",
    "light_bg":"F4F6F8",
    "white":   "FFFFFF",
    "lgrey":   "ECF0F1",
    "mgrey":   "BDC3C7",
    "dkgrey":  "95A5A6",
    # chart series
    "s1": "1A3A5C",   # norm cost / base
    "s2": "2980B9",   # surcharge
    "s3": "E67E22",   # penalty
    "s4": "95A5A6",   # raw / secondary
    "s5": "27AE60",   # green accent
    "s6": "E74C3C",   # red accent
    # category
    "BASE":     "D5F5E3",
    "SURCHARGE":"D6EAF8",
    "PENALTY":  "FDEBD0",
    "EXCLUDED": "E8DAEF",
}

# ── helpers ───────────────────────────────────────────────────────────────────
def fl(h):
    return PatternFill("solid", fgColor=h.lstrip("#"))

def bd(color="D5D8DC", style="thin"):
    s = Side(style=style, color=color)
    return Border(left=s, right=s, top=s, bottom=s)

def ft(sz=10, bold=False, col="1C2833", it=False, name="Calibri"):
    return Font(name=name, size=sz, bold=bold, color=col.lstrip("#"), italic=it)

def al(h="center", v="center", wrap=False):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap)

def cw(ws, d):
    for col, w in d.items():
        ws.column_dimensions[col].width = w

def rh(ws, d):
    for row, h in d.items():
        ws.row_dimensions[row].height = h

def cell(ws, row, col, value=None, bg=None, font=None, align=None, border=None, nfmt=None):
    c = ws.cell(row, col, value)
    if bg:     c.fill   = fl(bg)
    if font:   c.font   = font
    if align:  c.alignment = align
    if border: c.border = border
    if nfmt:   c.number_format = nfmt
    return c

def banner(ws, row, col_start, col_end, text, bg, fg="FFFFFF", sz=14, ht=38):
    ws.merge_cells(start_row=row, start_column=col_start,
                   end_row=row, end_column=col_end)
    ws.row_dimensions[row].height = ht
    for c in range(col_start, col_end+1):
        ws.cell(row, c).fill = fl(bg)
    c = ws.cell(row, col_start, text)
    c.font      = ft(sz, True, fg)
    c.alignment = al("center")
    c.border    = bd(bg)

def kpi(ws, row, col, label, value, bg, span=2, lsz=8, vsz=16):
    end = col + span - 1
    if span > 1:
        ws.merge_cells(start_row=row,   start_column=col, end_row=row,   end_column=end)
        ws.merge_cells(start_row=row+1, start_column=col, end_row=row+1, end_column=end)
    for r in (row, row+1):
        for c2 in range(col, end+1):
            ws.cell(r, c2).fill   = fl(bg)
            ws.cell(r, c2).border = bd(bg)
    lc = ws.cell(row, col, label)
    lc.font = ft(lsz, True, "FFFFFF"); lc.alignment = al("center")
    vc = ws.cell(row+1, col, value)
    vc.font = ft(vsz, True, "FFFFFF"); vc.alignment = al("center")

def write_hdr(ws, row, labels, bg, fg="FFFFFF", sz=9, ht=28):
    ws.row_dimensions[row].height = ht
    for c, txt in enumerate(labels, 1):
        cc = ws.cell(row, c, txt)
        cc.fill = fl(bg); cc.font = ft(sz, True, fg)
        cc.alignment = al("center", wrap=True); cc.border = bd()

def write_data(ws, row, vals, bg=None, bold=False, nfmt=None, ht=18, center_all=False):
    ws.row_dimensions[row].height = ht
    for c, v in enumerate(vals, 1):
        cc = ws.cell(row, c, v)
        cc.font   = ft(9, bold)
        cc.border = bd()
        if bg:   cc.fill = fl(bg)
        if nfmt and c in nfmt: cc.number_format = nfmt[c]
        is_num = isinstance(v, (int, float))
        cc.alignment = al("center") if (center_all or is_num) else al("left")

# ── chart anchor helper (TwoCellAnchor for precise positioning) ───────────────
def place_chart(ws, chart, from_col, from_row, to_col, to_row,
                col_off=0, row_off=0, col_off2=0, row_off2=0):
    """Place chart precisely using TwoCellAnchor (col/row are 0-indexed)."""
    anchor = TwoCellAnchor()
    anchor._from         = AnchorMarker(col=from_col, row=from_row, colOff=col_off,  rowOff=row_off)
    anchor.to            = AnchorMarker(col=to_col,   row=to_row,   colOff=col_off2, rowOff=row_off2)
    anchor.editAs        = "oneCell"
    chart.anchor         = anchor
    ws._charts.append(chart)

def styled_bar(title, orient="col", group="clustered", w=20, h=12):
    ch = BarChart()
    ch.type     = orient
    ch.grouping = group
    ch.title    = title
    ch.style    = 2
    ch.width    = w
    ch.height   = h
    ch.legend.position = "b"
    # Clean axes
    ch.y_axis.numFmt  = '$#,##0'
    ch.y_axis.majorGridlines = None
    ch.x_axis.tickLblPos = "low"
    ch.plot_area.layout  = Layout()
    return ch

# ─────────────────────────────────────────────────────────────────────────────
wb = Workbook()
wb.remove(wb.active)

# ═══════════════════════════════════════════════════════════════════════════
# SHEET 1 — DASHBOARD
# Every cell gets the light_bg wash; charts fill the lower half
# ═══════════════════════════════════════════════════════════════════════════
ws1 = wb.create_sheet("📊 Dashboard")
ws1.sheet_view.showGridLines = False
ws1.sheet_view.zoomScale     = 85

# background
for r in range(1, 80):
    for c in range(1, 18):
        ws1.cell(r, c).fill = fl(C["light_bg"])

# ── row heights ───────────────────────────────────────────────────────────
rh(ws1, {1:42, 2:8, 3:22, 4:38, 5:8, 6:22, 7:38, 8:10})

# ── col widths ────────────────────────────────────────────────────────────
for i in range(1, 18):
    ws1.column_dimensions[get_column_letter(i)].width = 10.5

# ── Title banner ──────────────────────────────────────────────────────────
banner(ws1, 1, 1, 17,
       "FJ SHOES  ·  SHIPMENT COST ANALYSIS  ·  USD ($)",
       C["navy"], sz=16, ht=42)

# ── KPI row 1 (row 3-4): spend summary ───────────────────────────────────
kpi(ws1, 3,  1, "TOTAL NORMALIZED SPEND",  f"${total_spend:,.0f}",       C["navy"],   2)
kpi(ws1, 3,  3, "SHIPMENTS ANALYZED",      "46",                          C["teal"],   2)
kpi(ws1, 3,  5, "CARRIERS BENCHMARKED",    "9",                           C["teal"],   2)
kpi(ws1, 3,  7, "AVG COST / SHIPMENT",     f"${norm['Normalized_Cost'].mean():,.2f}", C["slate"], 2)
kpi(ws1, 3,  9, "CHEAPEST CARRIER",        "FedEx  $17.19",               C["green"],  3)
kpi(ws1, 3, 12, "MOST EXPENSIVE",          "Safe Express  $28.08",        C["red"],    3)
kpi(ws1, 3, 15, "WORST 10% SHARE",         f"{worst_spend/total_spend*100:.0f}%",  C["purple"], 2)
kpi(ws1, 3, 17, "90th PCT",                f"${p90:.0f}",                 C["amber"],  1)

# ── KPI row 2 (row 6-7): cost breakdown ──────────────────────────────────
kpi(ws1, 6,  1, "TOTAL BASE",       f"${norm['Base_Cost'].sum():,.0f}",       C["green"],  2)
kpi(ws1, 6,  3, "TOTAL SURCHARGE",  f"${norm['Surcharge_Cost'].sum():,.0f}",  C["teal"],   2)
kpi(ws1, 6,  5, "TOTAL PENALTY",    f"${norm['Penalty_Cost'].sum():,.0f}",    C["orange"], 2)
kpi(ws1, 6,  7, "EXCLUDED (RAW)",   f"${norm['Excluded_Amount'].sum():,.0f}", C["purple"], 2)
kpi(ws1, 6,  9, "PENALTY CARRIERS", "Safe Exp · FedEx · Delhivery",           C["red"],    4)
kpi(ws1, 6, 13, "TOP RANK GAINER",  "Ecom Express  ↑3 places",                C["green"],  3)
kpi(ws1, 6, 16, "RANK LOSERS",      "Delhivery ↓4 · Ekart ↓3",               C["slate"],  2)

# ── Hidden chart data — rows 200+ ────────────────────────────────────────
DR = 200  # data start row (hidden)

# ---- Data block A: carrier raw vs norm (cols 1-3) ----
ws1.cell(DR, 1, "Carrier"); ws1.cell(DR, 2, "Norm"); ws1.cell(DR, 3, "Raw")
for i, (_, r) in enumerate(cs.iterrows()):
    ws1.cell(DR+1+i, 1, r["Carrier"])
    ws1.cell(DR+1+i, 2, round(r["Avg_Normalized_Cost"], 2))
    ws1.cell(DR+1+i, 3, round(r["Avg_Raw_Cost"], 2))
N = len(cs)

# ---- Data block B: cost composition by carrier (cols 5-8) ----
ws1.cell(DR, 5, "Carrier"); ws1.cell(DR, 6, "Base"); ws1.cell(DR, 7, "Surcharge"); ws1.cell(DR, 8, "Penalty")
for i, (_, r) in enumerate(cs.iterrows()):
    ws1.cell(DR+1+i, 5, r["Carrier"])
    ws1.cell(DR+1+i, 6, round(r["Avg_Base_Cost"], 2))
    ws1.cell(DR+1+i, 7, round(r["Avg_Surcharge_Cost"], 2))
    ws1.cell(DR+1+i, 8, round(r["Avg_Penalty_Cost"], 2))

# ---- Data block C: zone (cols 10-12) ----
zone_s = zone.sort_values("Zone")
ws1.cell(DR, 10, "Zone"); ws1.cell(DR, 11, "Surcharge"); ws1.cell(DR, 12, "Penalty")
for i, (_, r) in enumerate(zone_s.iterrows()):
    ws1.cell(DR+1+i, 10, f"Zone {int(r['Zone'])}")
    ws1.cell(DR+1+i, 11, round(r["Avg_Surcharge"], 2))
    ws1.cell(DR+1+i, 12, round(r["Avg_Penalty"], 2))
NZ = len(zone_s)

# ---- Data block D: cost bucket histogram (cols 14-15) ----
buckets = ["< $10","$10–15","$15–20","$20–25","$25–30","≥ $30"]
counts  = [
    (norm["Normalized_Cost"] < 10).sum(),
    ((norm["Normalized_Cost"] >= 10) & (norm["Normalized_Cost"] < 15)).sum(),
    ((norm["Normalized_Cost"] >= 15) & (norm["Normalized_Cost"] < 20)).sum(),
    ((norm["Normalized_Cost"] >= 20) & (norm["Normalized_Cost"] < 25)).sum(),
    ((norm["Normalized_Cost"] >= 25) & (norm["Normalized_Cost"] < 30)).sum(),
    (norm["Normalized_Cost"] >= 30).sum(),
]
ws1.cell(DR, 14, "Cost Bucket"); ws1.cell(DR, 15, "Shipments")
for i, (b, c) in enumerate(zip(buckets, counts)):
    ws1.cell(DR+1+i, 14, b)
    ws1.cell(DR+1+i, 15, int(c))

# ---- Data block E: penalty rate (cols 17-18) ----
ws1.cell(DR, 17, "Carrier"); ws1.cell(DR, 18, "Penalty Rate%")
for i, (_, r) in enumerate(cs.iterrows()):
    ws1.cell(DR+1+i, 17, r["Carrier"])
    ws1.cell(DR+1+i, 18, round(r["Penalty_Rate_Pct"], 1))

# ── CHART 1 — Carrier avg cost (Raw vs Norm) — big horizontal bar ────────
ch1 = styled_bar("Avg Cost per Shipment: Normalized vs Raw ($)", "bar", "clustered", w=22, h=14)
cats1 = Reference(ws1, min_col=1, min_row=DR+1, max_row=DR+N)
ch1.add_data(Reference(ws1, min_col=2, min_row=DR, max_row=DR+N), titles_from_data=True)
ch1.add_data(Reference(ws1, min_col=3, min_row=DR, max_row=DR+N), titles_from_data=True)
ch1.set_categories(cats1)
ch1.series[0].graphicalProperties.solidFill = C["s1"]
ch1.series[1].graphicalProperties.solidFill = C["s4"]
ch1.series[0].graphicalProperties.line.solidFill = C["s1"]
ch1.series[1].graphicalProperties.line.solidFill = C["s4"]
ch1.y_axis.numFmt = '$#,##0.00'
ch1.y_axis.majorGridlines = None
ws1.add_chart(ch1, "A9")

# ── CHART 2 — Stacked cost composition by carrier ────────────────────────
ch2 = styled_bar("Cost Composition by Carrier — Base · Surcharge · Penalty ($)", "bar", "stacked", w=22, h=14)
cats2 = Reference(ws1, min_col=5, min_row=DR+1, max_row=DR+N)
for col_i, color, lbl in [(6, C["s5"], "Base"), (7, C["s2"], "Surcharge"), (8, C["s3"], "Penalty")]:
    ch2.add_data(Reference(ws1, min_col=col_i, min_row=DR, max_row=DR+N), titles_from_data=True)
ch2.set_categories(cats2)
ch2.series[0].graphicalProperties.solidFill = C["s5"]
ch2.series[1].graphicalProperties.solidFill = C["s2"]
ch2.series[2].graphicalProperties.solidFill = C["s3"]
ch2.y_axis.numFmt = '$#,##0.00'
ch2.y_axis.majorGridlines = None
ws1.add_chart(ch2, "J9")

# ── CHART 3 — Cost bucket distribution ───────────────────────────────────
ch3 = styled_bar("Shipment Count by Cost Bucket ($)", "col", "clustered", w=16, h=12)
cats3 = Reference(ws1, min_col=14, min_row=DR+1, max_row=DR+6)
ch3.add_data(Reference(ws1, min_col=15, min_row=DR, max_row=DR+6), titles_from_data=True)
ch3.set_categories(cats3)
ch3.series[0].graphicalProperties.solidFill = C["purple"]
ch3.y_axis.numFmt = '0'
ch3.y_axis.majorGridlines = None
ws1.add_chart(ch3, "A37")

# ── CHART 4 — Penalty rate by carrier ────────────────────────────────────
ch4 = styled_bar("Penalty Rate by Carrier (%)", "bar", "clustered", w=16, h=12)
cats4 = Reference(ws1, min_col=17, min_row=DR+1, max_row=DR+N)
ch4.add_data(Reference(ws1, min_col=18, min_row=DR, max_row=DR+N), titles_from_data=True)
ch4.set_categories(cats4)
ch4.series[0].graphicalProperties.solidFill = C["red"]
ch4.y_axis.numFmt = '0"%"'
ch4.y_axis.majorGridlines = None
ws1.add_chart(ch4, "J37")

# ── CHART 5 — Zone composition ───────────────────────────────────────────
ch5 = styled_bar("Cost Composition by Zone ($)", "col", "stacked", w=14, h=12)
cats5 = Reference(ws1, min_col=10, min_row=DR+1, max_row=DR+NZ)
ch5.add_data(Reference(ws1, min_col=11, min_row=DR, max_row=DR+NZ), titles_from_data=True)
ch5.add_data(Reference(ws1, min_col=12, min_row=DR, max_row=DR+NZ), titles_from_data=True)
ch5.set_categories(cats5)
ch5.series[0].graphicalProperties.solidFill = C["s2"]
ch5.series[1].graphicalProperties.solidFill = C["s3"]
ch5.y_axis.numFmt = '$#,##0'
ch5.y_axis.majorGridlines = None
ws1.add_chart(ch5, "A56")

# ─────────────────────────────────────────────────────────────────────────
# SHEET 2 — CARRIER SCORECARD
# ─────────────────────────────────────────────────────────────────────────
ws2 = wb.create_sheet("🏆 Carrier Scorecard")
ws2.sheet_view.showGridLines = False
ws2.sheet_view.zoomScale = 90
ws2.freeze_panes = "A5"

for r in range(1, 100):
    for c in range(1, 16):
        ws2.cell(r, c).fill = fl(C["light_bg"])

rh(ws2, {1:42, 2:8, 3:22, 4:32})
cw(ws2, {"A":20,"B":8,"C":13,"D":13,"E":11,"F":10,
          "G":12,"H":13,"I":12,"J":11,"K":9,"L":9,"M":9,"N":9,"O":9})

banner(ws2, 1, 1, 13, "CARRIER SCORECARD  ·  Raw vs Normalized Cost  ·  Rank Shift Analysis",
       C["navy"], sz=14, ht=42)

# Legend strip
legends = [("↑  IMPROVED after normalization", C["green"]),
           ("→  UNCHANGED", C["slate"]),
           ("↓  WORSENED after normalization", C["red"])]
for i, (txt, bg) in enumerate(legends):
    c2 = ws2.cell(2, i*3+1, txt)
    c2.fill = fl(bg); c2.font = ft(8, True, "FFFFFF"); c2.alignment = al("center")
    c2.border = bd(bg)
    if i < 2:
        ws2.merge_cells(start_row=2, start_column=i*3+1, end_row=2, end_column=i*3+3)
    else:
        ws2.merge_cells(start_row=2, start_column=7, end_row=2, end_column=9)

# Sub-headers
ws2.row_dimensions[3].height = 18
for txt, col, cols in [("CARRIER INFO", 1, 2), ("COST COMPARISON", 3, 4),
                        ("COST BREAKDOWN", 7, 3), ("PERFORMANCE", 10, 2), ("RANKING", 12, 2)]:
    end = col + cols - 1
    ws2.merge_cells(start_row=3, start_column=col, end_row=3, end_column=end)
    for c2 in range(col, end+1):
        ws2.cell(3, c2).fill = fl(C["slate"])
    cc = ws2.cell(3, col, txt)
    cc.font = ft(8, True, "FFFFFF"); cc.alignment = al("center")

hdrs = ["Carrier","Ships","Raw\nAvg ($)","Norm\nAvg ($)",
        "Δ ($)","Δ (%)","Base\n($)","Surcharge\n($)","Penalty\n($)",
        "Penalty\nRate","Rank\nRaw","Rank\nNorm","Shift"]
write_hdr(ws2, 4, hdrs, C["slate"], ht=32, sz=9)

ROW_COLORS = {
    0:  ("E8F5E9","2E7D32"),   # cheapest → dark green label
    1:  ("E3F2FD","1565C0"),
    2:  ("E8F5E9","2E7D32"),
    3:  ("E3F2FD","1565C0"),
    4:  ("FFF9C4","F57F17"),
    5:  ("FCE4EC","880E4F"),
    6:  ("FCE4EC","880E4F"),
    7:  ("FFEBEE","B71C1C"),
    8:  ("FFCDD2","B71C1C"),   # most expensive → deep red
}
for i, (_, r) in enumerate(cs.iterrows()):
    rn    = 5 + i
    ws2.row_dimensions[rn].height = 22
    shift = int(r["Rank_Shift"])
    row_bg, _ = ROW_COLORS.get(i, (C["lgrey"], C["slate"]))
    arrow = f"↑ {abs(shift)}" if shift > 0 else (f"↓ {abs(shift)}" if shift < 0 else "→  0")
    vals  = [
        r["Carrier"], int(r["Shipment_Count"]),
        round(r["Avg_Raw_Cost"],2), round(r["Avg_Normalized_Cost"],2),
        round(r["Norm_Change_Per_Ship"],2), f"{r['Norm_Change_Pct']:.1f}%",
        round(r["Avg_Base_Cost"],2), round(r["Avg_Surcharge_Cost"],2),
        round(r["Avg_Penalty_Cost"],2), f"{r['Penalty_Rate_Pct']:.0f}%",
        int(r["Rank_Raw"]), int(r["Rank_Norm"]), arrow,
    ]
    write_data(ws2, rn, vals, bg=row_bg,
               nfmt={3:"$#,##0.00",4:"$#,##0.00",5:"$#,##0.00",
                     7:"$#,##0.00",8:"$#,##0.00",9:"$#,##0.00"},
               center_all=True)
    ws2.cell(rn, 1).alignment = al("left")
    ws2.cell(rn, 1).font = ft(9, True)
    # Shift cell colour
    sc = ws2.cell(rn, 13)
    sc.font = ft(10, True, C["green"] if shift > 0 else (C["red"] if shift < 0 else C["dkgrey"]))

# Heat-map: Norm cost column D
ws2.conditional_formatting.add(
    f"D5:D{5+N-1}",
    ColorScaleRule(start_type="min", start_color="63BE7B",
                   mid_type="percentile", mid_value=50, mid_color="FFEB84",
                   end_type="max", end_color="F8696B")
)
# Data bar: penalty col I
ws2.conditional_formatting.add(
    f"I5:I{5+N-1}",
    DataBarRule(start_type="min", end_type="max", color=C["orange"])
)
# Data bar: penalty rate col J
ws2.conditional_formatting.add(
    f"J5:J{5+N-1}",
    DataBarRule(start_type="min", end_type="max", color=C["red"])
)

# Totals row
tr2 = 5 + N
ws2.row_dimensions[tr2].height = 22
for col2, val2 in [(1,"TOTAL / AVG"), (3,round(carrier["Avg_Raw_Cost"].mean(),2)),
                    (4,round(carrier["Avg_Normalized_Cost"].mean(),2)),
                    (7,round(carrier["Avg_Base_Cost"].mean(),2)),
                    (8,round(carrier["Avg_Surcharge_Cost"].mean(),2)),
                    (9,round(carrier["Avg_Penalty_Cost"].mean(),2))]:
    cc = ws2.cell(tr2, col2, val2)
    cc.fill = fl(C["navy"]); cc.font = ft(9, True, "FFFFFF")
    cc.alignment = al("center"); cc.border = bd(C["navy"])
    if isinstance(val2, float): cc.number_format = "$#,##0.00"

# ── Charts for Carrier sheet ──────────────────────────────────────────────
cd2 = 200
ws2.cell(cd2, 1, "Carrier"); ws2.cell(cd2, 2, "Norm Cost"); ws2.cell(cd2, 3, "Penalty")
for i, (_, r) in enumerate(cs.iterrows()):
    ws2.cell(cd2+1+i, 1, r["Carrier"])
    ws2.cell(cd2+1+i, 2, round(r["Avg_Normalized_Cost"] - r["Avg_Penalty_Cost"], 2))
    ws2.cell(cd2+1+i, 3, round(r["Avg_Penalty_Cost"], 2))

ch_cs1 = styled_bar("Normalized Cost: Base+Surcharge vs Penalty ($)", "bar", "stacked", w=20, h=14)
cats_cs1 = Reference(ws2, min_col=1, min_row=cd2+1, max_row=cd2+N)
ch_cs1.add_data(Reference(ws2, min_col=2, min_row=cd2, max_row=cd2+N), titles_from_data=True)
ch_cs1.add_data(Reference(ws2, min_col=3, min_row=cd2, max_row=cd2+N), titles_from_data=True)
ch_cs1.set_categories(cats_cs1)
ch_cs1.series[0].graphicalProperties.solidFill = C["s1"]
ch_cs1.series[1].graphicalProperties.solidFill = C["s3"]
ch_cs1.y_axis.numFmt = '$#,##0.00'; ch_cs1.y_axis.majorGridlines = None
ws2.add_chart(ch_cs1, f"A{5+N+2}")

# Rank comparison
ws2.cell(cd2, 5, "Carrier"); ws2.cell(cd2, 6, "Raw Rank"); ws2.cell(cd2, 7, "Norm Rank")
for i, (_, r) in enumerate(cs.iterrows()):
    ws2.cell(cd2+1+i, 5, r["Carrier"])
    ws2.cell(cd2+1+i, 6, int(r["Rank_Raw"]))
    ws2.cell(cd2+1+i, 7, int(r["Rank_Norm"]))

ch_rank = styled_bar("Carrier Rank: Before vs After Normalization", "bar", "clustered", w=20, h=14)
cats_r = Reference(ws2, min_col=5, min_row=cd2+1, max_row=cd2+N)
ch_rank.add_data(Reference(ws2, min_col=6, min_row=cd2, max_row=cd2+N), titles_from_data=True)
ch_rank.add_data(Reference(ws2, min_col=7, min_row=cd2, max_row=cd2+N), titles_from_data=True)
ch_rank.set_categories(cats_r)
ch_rank.series[0].graphicalProperties.solidFill = C["s4"]
ch_rank.series[1].graphicalProperties.solidFill = C["s1"]
ch_rank.y_axis.numFmt = '0'; ch_rank.y_axis.majorGridlines = None
ws2.add_chart(ch_rank, f"J{5+N+2}")

# ─────────────────────────────────────────────────────────────────────────
# SHEET 3 — NORMALIZED SHIPMENTS (data + heat-maps)
# ─────────────────────────────────────────────────────────────────────────
ws3 = wb.create_sheet("📦 Shipments")
ws3.sheet_view.showGridLines = False
ws3.sheet_view.zoomScale = 90
ws3.freeze_panes = "A3"

for r in range(1, 60):
    for c in range(1, 15):
        ws3.cell(r, c).fill = fl(C["light_bg"])

rh(ws3, {1:42, 2:8})
banner(ws3, 1, 1, 14,
       "NORMALIZED SHIPMENTS  ·  Red rows = Worst 10%  ·  Heat-map on cost  ·  Data bars on penalty",
       C["teal"], sz=13, ht=42)

hdrs3 = ["Tracking #","Carrier","Service","Zone","Wt",
          "Date","Base ($)","Surcharge ($)","Penalty ($)",
          "Norm Cost ($)","Raw Total ($)","Δ Excl ($)","Penalty Types","Lines"]
write_hdr(ws3, 2, hdrs3, C["teal"], ht=30, sz=9)
cw(ws3, {"A":22,"B":16,"C":13,"D":6,"E":5,
          "F":12,"G":11,"H":13,"I":11,"J":15,"K":12,"L":11,"M":30,"N":5})

disp3 = norm.sort_values("Normalized_Cost", ascending=False)
for i, (_, r) in enumerate(disp3.iterrows()):
    rn = 3 + i
    ws3.row_dimensions[rn].height = 16
    is_w = r["Normalized_Cost"] >= p90
    bg   = "FFCDD2" if is_w else ("F1F8E9" if i % 2 == 0 else C["white"])
    pen  = str(r.get("Penalty_Types","")) if pd.notna(r.get("Penalty_Types")) else "—"
    vals = [
        r["Tracking_Number"], r["Carrier"], r["Service_Level"],
        f"Z{int(r['Zone'])}" if pd.notna(r["Zone"]) else "",
        r["Weight_lbs"], str(r["Delivery_Date"])[:10],
        round(r["Base_Cost"],2), round(r["Surcharge_Cost"],2),
        round(r["Penalty_Cost"],2), round(r["Normalized_Cost"],2),
        round(r["Raw_Total_Cost"],2), round(r["Normalization_Delta"],2),
        pen, int(r["Num_Charge_Types"]) if pd.notna(r.get("Num_Charge_Types")) else 0,
    ]
    write_data(ws3, rn, vals, bg=bg,
               nfmt={7:"$#,##0.00",8:"$#,##0.00",9:"$#,##0.00",
                     10:"$#,##0.00",11:"$#,##0.00",12:"$#,##0.00"}, ht=16)
    ws3.cell(rn, 1).alignment = al("left")
    ws3.cell(rn, 13).alignment = al("left", wrap=True)
    if is_w: ws3.cell(rn, 10).font = ft(9, True, C["red"])

# Heat-map: Norm Cost (col J = 10)
lr3 = 3 + len(norm) - 1
ws3.conditional_formatting.add(f"J3:J{lr3}",
    ColorScaleRule(start_type="min", start_color="63BE7B",
                   mid_type="percentile", mid_value=50, mid_color="FFEB84",
                   end_type="max", end_color="F8696B"))
ws3.conditional_formatting.add(f"I3:I{lr3}",
    DataBarRule(start_type="min", end_type="max", color=C["orange"]))
ws3.conditional_formatting.add(f"H3:H{lr3}",
    DataBarRule(start_type="min", end_type="max", color="2980B9"))

# Totals
tr3 = lr3 + 1
ws3.row_dimensions[tr3].height = 22
for col3, val3 in [(1,"TOTAL"),(7,round(norm["Base_Cost"].sum(),2)),
                    (8,round(norm["Surcharge_Cost"].sum(),2)),
                    (9,round(norm["Penalty_Cost"].sum(),2)),
                    (10,round(total_spend,2))]:
    cc3 = ws3.cell(tr3, col3, val3)
    cc3.fill = fl(C["navy"]); cc3.font = ft(10, True, "FFFFFF")
    cc3.alignment = al("center"); cc3.border = bd(C["navy"])
    if isinstance(val3, float): cc3.number_format = "$#,##0.00"

# ─────────────────────────────────────────────────────────────────────────
# SHEET 4 — WORST 10%
# ─────────────────────────────────────────────────────────────────────────
ws4 = wb.create_sheet("🚨 Worst 10%")
ws4.sheet_view.showGridLines = False
ws4.sheet_view.zoomScale = 90

for r in range(1, 80):
    for c in range(1, 16):
        ws4.cell(r, c).fill = fl(C["light_bg"])

rh(ws4, {1:42, 2:8, 3:22, 4:38, 5:10})
banner(ws4, 1, 1, 15,
       f"WORST 10%  ·  {len(worst)} Shipments  ·  ≥ ${p90:.0f} Threshold  ·  ${worst_spend:.0f} = {worst_spend/total_spend*100:.0f}% of Total Spend",
       C["red"], sz=13, ht=42)

rest_avg = norm[norm["Normalized_Cost"] < p90]["Normalized_Cost"].mean()
kpi(ws4, 3,  1, "THRESHOLD",           f"${p90:.0f}",             C["red"],    2)
kpi(ws4, 3,  3, "WORST 10% COUNT",     str(len(worst)),            C["red"],    2)
kpi(ws4, 3,  5, "THEIR SPEND",         f"${worst_spend:.0f}",      "922B21",   2)
kpi(ws4, 3,  7, "% OF TOTAL",          f"{worst_spend/total_spend*100:.1f}%", C["purple"], 2)
kpi(ws4, 3,  9, "WORST AVG",           f"${worst['Normalized_Cost'].mean():,.2f}", C["orange"], 2)
kpi(ws4, 3, 11, "REST AVG",            f"${rest_avg:,.2f}",        C["teal"],   2)
kpi(ws4, 3, 13, "PREMIUM OVER REST",   f"+{(worst['Normalized_Cost'].mean()-rest_avg)/rest_avg*100:.0f}%", C["amber"], 2)
kpi(ws4, 3, 15, "ANOMALY",             "Penalties dominant",       C["slate"],  1)

# Worst shipments table
hdrs4 = ["Tracking #","Carrier","Service","Zone","Base ($)","Surcharge ($)",
          "Penalty ($)","Norm Cost ($)","% of Total","Penalty Types"]
write_hdr(ws4, 6, hdrs4, C["red"], ht=30)
cw(ws4, {"A":22,"B":16,"C":12,"D":7,"E":12,"F":14,"G":12,"H":14,"I":10,"J":35,
          "K":10,"L":10,"M":10,"N":10,"O":10})

w_disp = worst.sort_values("Normalized_Cost", ascending=False)
for i, (_, r) in enumerate(w_disp.iterrows()):
    rn = 7 + i
    ws4.row_dimensions[rn].height = 22
    pct = r["Normalized_Cost"] / total_spend * 100
    bg4 = "FFCDD2" if i == 0 else ("FCE4EC" if i % 2 == 0 else "FFEBEE")
    pen4 = str(r.get("Penalty_Types","")) if pd.notna(r.get("Penalty_Types")) else "—"
    vals4 = [r["Tracking_Number"], r["Carrier"], r["Service_Level"],
              f"Z{int(r['Zone'])}" if pd.notna(r.get("Zone")) else "",
              round(r["Base_Cost"],2), round(r["Surcharge_Cost"],2),
              round(r["Penalty_Cost"],2), round(r["Normalized_Cost"],2),
              f"{pct:.1f}%", pen4]
    write_data(ws4, rn, vals4, bg=bg4,
               nfmt={5:"$#,##0.00",6:"$#,##0.00",7:"$#,##0.00",8:"$#,##0.00"},
               center_all=True)
    ws4.cell(rn, 1).alignment = al("left")
    ws4.cell(rn, 10).alignment = al("left", wrap=True)
    ws4.cell(rn, 8).font = ft(10, True, C["red"])

# DataBar on penalty and norm cost
ws4.conditional_formatting.add(f"G7:G{7+len(worst)-1}",
    DataBarRule(start_type="min", end_type="max", color=C["orange"]))
ws4.conditional_formatting.add(f"H7:H{7+len(worst)-1}",
    DataBarRule(start_type="min", end_type="max", color=C["red"]))

# Charts
cd4 = 200
# Carrier concentration
cc_vals = worst["Carrier"].value_counts()
ws4.cell(cd4, 1, "Carrier"); ws4.cell(cd4, 2, "Count")
for i, (k, v) in enumerate(cc_vals.items()):
    ws4.cell(cd4+1+i, 1, k); ws4.cell(cd4+1+i, 2, int(v))
ch4a = styled_bar("Worst 10% — Shipments by Carrier", "col", "clustered", w=14, h=11)
ch4a.add_data(Reference(ws4, min_col=2, min_row=cd4, max_row=cd4+len(cc_vals)), titles_from_data=True)
ch4a.set_categories(Reference(ws4, min_col=1, min_row=cd4+1, max_row=cd4+len(cc_vals)))
ch4a.series[0].graphicalProperties.solidFill = C["red"]
ch4a.y_axis.numFmt = '0'; ch4a.y_axis.majorGridlines = None
table_end4 = 7 + len(worst)
ws4.add_chart(ch4a, f"A{table_end4+2}")

# Zone concentration
zc_vals = worst["Zone"].value_counts().sort_index()
ws4.cell(cd4, 4, "Zone"); ws4.cell(cd4, 5, "Count")
for i, (k, v) in enumerate(zc_vals.items()):
    ws4.cell(cd4+1+i, 4, f"Zone {int(k)}"); ws4.cell(cd4+1+i, 5, int(v))
ch4b = styled_bar("Worst 10% — Shipments by Zone", "col", "clustered", w=14, h=11)
ch4b.add_data(Reference(ws4, min_col=5, min_row=cd4, max_row=cd4+len(zc_vals)), titles_from_data=True)
ch4b.set_categories(Reference(ws4, min_col=4, min_row=cd4+1, max_row=cd4+len(zc_vals)))
ch4b.series[0].graphicalProperties.solidFill = C["purple"]
ch4b.y_axis.numFmt = '0'; ch4b.y_axis.majorGridlines = None
ws4.add_chart(ch4b, f"H{table_end4+2}")

# ─────────────────────────────────────────────────────────────────────────
# SHEET 5 — ZONE & SERVICE  (full charts + compact tables)
# ─────────────────────────────────────────────────────────────────────────
ws5 = wb.create_sheet("🗺 Zone & Service")
ws5.sheet_view.showGridLines = False
ws5.sheet_view.zoomScale = 90

for r in range(1, 90):
    for c in range(1, 16):
        ws5.cell(r, c).fill = fl(C["light_bg"])

rh(ws5, {1:42, 2:8})
banner(ws5, 1, 1, 15, "ZONE & SERVICE LEVEL ANALYSIS", C["teal"], sz=14, ht=42)
cw(ws5, {"A":14,"B":8,"C":13,"D":13,"E":13,"F":12,"G":12,"H":10,
          "I":10,"J":10,"K":10,"L":10,"M":10,"N":10,"O":10})

# Zone table
write_hdr(ws5, 3, ["Zone","Ships","Avg Norm ($)","Avg Raw ($)","Total ($)","Surch ($)","Penalty ($)","Penalty%"],
          C["teal"], ht=28)
for i, (_, r) in enumerate(zone_s.iterrows()):
    rn = 4 + i
    ws5.row_dimensions[rn].height = 20
    bg5 = "E3F2FD" if i % 2 == 0 else C["white"]
    vals5 = [f"Zone {int(r['Zone'])}", int(r["Shipments"]),
              round(r["Avg_Norm_Cost"],2), round(r["Avg_Raw_Cost"],2),
              round(r["Total_Spend"],2), round(r["Avg_Surcharge"],2),
              round(r["Avg_Penalty"],2), f"{r['Penalty_Rate']:.0f}%"]
    write_data(ws5, rn, vals5, bg=bg5,
               nfmt={3:"$#,##0.00",4:"$#,##0.00",5:"$#,##0.00",6:"$#,##0.00",7:"$#,##0.00"},
               center_all=True)
    ws5.cell(rn, 1).alignment = al("left"); ws5.cell(rn, 1).font = ft(9, True)

# Heat-map on Avg Norm
zend = 4 + len(zone_s) - 1
ws5.conditional_formatting.add(f"C4:C{zend}",
    ColorScaleRule(start_type="min", start_color="63BE7B",
                   mid_type="percentile", mid_value=50, mid_color="FFEB84",
                   end_type="max", end_color="F8696B"))
ws5.conditional_formatting.add(f"G4:G{zend}",
    DataBarRule(start_type="min", end_type="max", color=C["orange"]))

# Service level table
sv_row = zend + 3
write_hdr(ws5, sv_row, ["Service Level","Ships","Avg Norm ($)","Base ($)","Surch ($)","Penalty ($)","Pen Share%"],
          C["orange"], ht=28)
svc_disp = svc.sort_values("Avg_Norm_Cost", ascending=False)
for i, (_, r) in enumerate(svc_disp.iterrows()):
    rn = sv_row + 1 + i
    ws5.row_dimensions[rn].height = 20
    bg6 = "FFF3E0" if r["Penalty_Share_Pct"] > 50 else ("F1F8E9" if i % 2 == 0 else C["white"])
    vals6 = [r["Service_Level"], int(r["Shipments"]),
              round(r["Avg_Norm_Cost"],2), round(r["Avg_Base"],2),
              round(r["Avg_Surcharge"],2), round(r["Avg_Penalty"],2),
              f"{r['Penalty_Share_Pct']:.0f}%"]
    write_data(ws5, rn, vals6, bg=bg6,
               nfmt={3:"$#,##0.00",4:"$#,##0.00",5:"$#,##0.00",6:"$#,##0.00"},
               center_all=True)
    ws5.cell(rn, 1).alignment = al("left"); ws5.cell(rn, 1).font = ft(9, True)

sv_end = sv_row + len(svc_disp)
ws5.conditional_formatting.add(f"C{sv_row+1}:C{sv_end}",
    ColorScaleRule(start_type="min", start_color="63BE7B",
                   mid_type="percentile", mid_value=50, mid_color="FFEB84",
                   end_type="max", end_color="F8696B"))
ws5.conditional_formatting.add(f"F{sv_row+1}:F{sv_end}",
    DataBarRule(start_type="min", end_type="max", color=C["orange"]))

# Zone chart data
cd5 = 200
ws5.cell(cd5, 1, "Zone"); ws5.cell(cd5, 2, "Surcharge"); ws5.cell(cd5, 3, "Penalty")
for i, (_, r) in enumerate(zone_s.iterrows()):
    ws5.cell(cd5+1+i, 1, f"Zone {int(r['Zone'])}")
    ws5.cell(cd5+1+i, 2, round(r["Avg_Surcharge"],2))
    ws5.cell(cd5+1+i, 3, round(r["Avg_Penalty"],2))

ch5a = styled_bar("Cost Composition by Zone ($)", "col", "stacked", w=18, h=14)
ch5a.add_data(Reference(ws5, min_col=2, min_row=cd5, max_row=cd5+NZ), titles_from_data=True)
ch5a.add_data(Reference(ws5, min_col=3, min_row=cd5, max_row=cd5+NZ), titles_from_data=True)
ch5a.set_categories(Reference(ws5, min_col=1, min_row=cd5+1, max_row=cd5+NZ))
ch5a.series[0].graphicalProperties.solidFill = C["s2"]
ch5a.series[1].graphicalProperties.solidFill = C["s3"]
ch5a.y_axis.numFmt = '$#,##0'; ch5a.y_axis.majorGridlines = None
ws5.add_chart(ch5a, "I3")

# Service level chart data
ws5.cell(cd5, 5, "Service"); ws5.cell(cd5, 6, "Surcharge"); ws5.cell(cd5, 7, "Penalty")
for i, (_, r) in enumerate(svc_disp.iterrows()):
    ws5.cell(cd5+1+i, 5, r["Service_Level"])
    ws5.cell(cd5+1+i, 6, round(r["Avg_Surcharge"],2))
    ws5.cell(cd5+1+i, 7, round(r["Avg_Penalty"],2))
NS = len(svc_disp)

ch5b = styled_bar("Cost Composition by Service Level ($)", "bar", "stacked", w=18, h=14)
ch5b.add_data(Reference(ws5, min_col=6, min_row=cd5, max_row=cd5+NS), titles_from_data=True)
ch5b.add_data(Reference(ws5, min_col=7, min_row=cd5, max_row=cd5+NS), titles_from_data=True)
ch5b.set_categories(Reference(ws5, min_col=5, min_row=cd5+1, max_row=cd5+NS))
ch5b.series[0].graphicalProperties.solidFill = C["s2"]
ch5b.series[1].graphicalProperties.solidFill = C["s3"]
ch5b.y_axis.numFmt = '$#,##0'; ch5b.y_axis.majorGridlines = None
ws5.add_chart(ch5b, "I22")

# ─────────────────────────────────────────────────────────────────────────
# SHEET 6 — CHARGE TAXONOMY
# ─────────────────────────────────────────────────────────────────────────
ws6 = wb.create_sheet("🏷 Taxonomy")
ws6.sheet_view.showGridLines = False
ws6.sheet_view.zoomScale = 90
ws6.freeze_panes = "A3"

for r in range(1, 5):
    for c in range(1, 8):
        ws6.cell(r, c).fill = fl(C["light_bg"])

rh(ws6, {1:42, 2:8})
banner(ws6, 1, 1, 7, "CHARGE TYPE TAXONOMY  ·  Colour = Category", C["purple"], sz=13, ht=42)
write_hdr(ws6, 2, ["Charge Type","Category","✓/✗","Count","Total ($)","Avg ($)","Trend"],
          C["purple"], ht=28)
cw(ws6, {"A":48,"B":12,"C":5,"D":7,"E":12,"F":10,"G":18})

charge_contrib = (
    df_raw.groupby(["Cat","Charge Type"])
    .agg(Count=("Charge","count"), Total=("Charge","sum"), Avg=("Charge","mean"))
    .reset_index().sort_values(["Cat","Total"], ascending=[True,False])
)
dec_icon = {"BASE":"✅","SURCHARGE":"✅","PENALTY":"⚠","EXCLUDED":"❌"}
cat_hdr_colors = {"BASE":C["green"],"SURCHARGE":C["teal"],"PENALTY":C["orange"],"EXCLUDED":C["purple"]}

last_cat = None
rn6 = 3
for _, r in charge_contrib.iterrows():
    cat = r["Cat"]
    # Category separator
    if cat != last_cat:
        ws6.row_dimensions[rn6].height = 18
        ws6.merge_cells(start_row=rn6, start_column=1, end_row=rn6, end_column=7)
        cc6 = ws6.cell(rn6, 1, f"  {'━'*4}  {cat}  —  {dec_icon.get(cat,'')}  {'━'*4}")
        cc6.fill = fl(cat_hdr_colors.get(cat, C["slate"]))
        cc6.font = ft(9, True, "FFFFFF"); cc6.alignment = al("left")
        rn6 += 1
        last_cat = cat

    ws6.row_dimensions[rn6].height = 14
    bg6 = C.get(cat, C["white"])
    vals6 = [r["Charge Type"], cat, dec_icon.get(cat,""),
              r["Count"], round(r["Total"],2), round(r["Avg"],2), ""]
    write_data(ws6, rn6, vals6, bg=bg6,
               nfmt={5:"$#,##0.00",6:"$#,##0.00"})
    ws6.cell(rn6, 1).alignment = al("left")
    rn6 += 1

# DataBar on Total
ws6.conditional_formatting.add(f"E3:E{rn6}",
    DataBarRule(start_type="min", end_type="max", color="7D3C98"))

# ─────────────────────────────────────────────────────────────────────────
# SHEET 7 — RAW DATA
# ─────────────────────────────────────────────────────────────────────────
ws7 = wb.create_sheet("📋 Raw Data")
ws7.sheet_view.showGridLines = False
ws7.sheet_view.zoomScale = 90
ws7.freeze_panes = "A3"

rh(ws7, {1:42, 2:8})
banner(ws7, 1, 1, 12, "RAW DATA  ·  214 charge lines  ·  Colour-coded by taxonomy category", C["slate"], sz=13, ht=42)
write_hdr(ws7, 2, ["Tracking #","Carrier","Service","Zone","Weight",
                    "Charge Type","Charge ($)","Category","Zone✓","Wt✓","Pickup Zip","Dropoff Zip"],
          C["slate"], ht=28)
cw(ws7, {"A":20,"B":15,"C":12,"D":8,"E":8,"F":38,
          "G":10,"H":11,"I":6,"J":6,"K":11,"L":11})

df_raw["_zc"] = df_raw["Zones"].astype(str).str.replace("Zone ","",regex=False).str.strip()
df_raw["_zc"] = pd.to_numeric(df_raw["_zc"], errors="coerce")
df_raw["_wc"] = df_raw["Weight (lbs)"].astype(str).str.replace(" lbs","",regex=False)
df_raw["_wc"] = pd.to_numeric(df_raw["_wc"], errors="coerce")

for i, (_, r) in enumerate(df_raw.iterrows()):
    rn = 3 + i
    ws7.row_dimensions[rn].height = 13
    cat7 = r["Cat"]
    bg7  = C.get(cat7, C["white"])
    vals7 = [str(r["Tracking Number"]), r["Carrier Name"], r["Service Level"],
              str(r["Zones"]), str(r["Weight (lbs)"]), r["Charge Type"],
              r["Charge"], cat7,
              r["_zc"] if pd.notna(r["_zc"]) else "",
              r["_wc"] if pd.notna(r["_wc"]) else "",
              r["Pickup Zipcode"], r["Dropoff Zipcode"]]
    write_data(ws7, rn, vals7, bg=bg7, nfmt={7:"$#,##0.00"}, ht=13, center_all=True)
    ws7.cell(rn, 1).alignment = al("left")
    ws7.cell(rn, 6).alignment = al("left")

# Legend
lr7 = 3 + len(df_raw) + 1
ws7.row_dimensions[lr7].height = 22
for j, (cat7l, bg7l, icon7) in enumerate([
    ("BASE",      C["BASE"],      "✅ Include"),
    ("SURCHARGE", C["SURCHARGE"], "✅ Include"),
    ("PENALTY",   C["PENALTY"],   "⚠  Flagged"),
    ("EXCLUDED",  C["EXCLUDED"],  "❌ Excluded"),
]):
    cc7 = ws7.cell(lr7, j+1, f"{icon7}  {cat7l}")
    cc7.fill = fl(bg7l); cc7.font = ft(9, True)
    cc7.alignment = al(); cc7.border = bd()

# ─────────────────────────────────────────────────────────────────────────
# SAVE
# ─────────────────────────────────────────────────────────────────────────
OUT_PATH = OUT_DIR / "FJ_Shipment_Cost_Model.xlsx"
wb.save(OUT_PATH)
print(f"✅  Saved: {OUT_PATH}")
print("    Sheets:", " | ".join(ws.title for ws in wb.worksheets))
