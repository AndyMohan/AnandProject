"""
SMART BOQ COST CALCULATOR WITH MARKET BENCHMARKING
====================================================
INPUT  : Excel with columns:
         Sr No. | Item | Quantity | Units | Contractor Rate | Market Rate

OUTPUT : boq_analysis.xlsx  +  boq_charts.png

Outputs:
  1. Material Cost Comparison (bar charts)
  2. Total Project Cost Comparison
  3. Pricing Analysis – Competitive vs Overpriced + % diff
  4. Overall Price Hike %
  5. Cost Contribution Pie Chart
  6. Insights Summary
"""

import sys
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
from matplotlib.gridspec import GridSpec
from matplotlib.ticker import FuncFormatter
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import warnings
warnings.filterwarnings('ignore')

# ─────────────────────────────────────────────────────────
# CONFIG
# ─────────────────────────────────────────────────────────
INPUT_FILE = sys.argv[1] if len(sys.argv) > 1 else "/mnt/user-data/uploads/Andypyproject1.xlsx"
OUT_EXCEL  = "/mnt/user-data/outputs/boq_analysis.xlsx"
OUT_CHART  = "/mnt/user-data/outputs/boq_charts.png"

# ─────────────────────────────────────────────────────────
# 1. LOAD DATA
# ─────────────────────────────────────────────────────────
raw = pd.read_excel(INPUT_FILE, header=None)

header_row = None
for i, row in raw.iterrows():
    vals = [str(v).strip().lower() for v in row]
    if any("sr no" in v or "serial" in v or "item" == v for v in vals):
        if any("contractor" in v or "market" in v for v in vals):
            header_row = i
            break

df = pd.read_excel(INPUT_FILE, header=header_row)
df.dropna(how="all", inplace=True)
df = df[df.iloc[:, 0].notna()].reset_index(drop=True)

# Assign columns by position
df.columns = ["sr_no", "item", "quantity", "unit", "contractor_rate", "market_rate"]

for col in ["quantity", "contractor_rate", "market_rate"]:
    df[col] = pd.to_numeric(df[col], errors="coerce")

df.dropna(subset=["quantity", "contractor_rate", "market_rate"], inplace=True)
df = df.reset_index(drop=True)

# ─────────────────────────────────────────────────────────
# 2. CALCULATIONS
# ─────────────────────────────────────────────────────────
df["contractor_cost"] = df["quantity"] * df["contractor_rate"]
df["market_cost"]     = df["quantity"] * df["market_rate"]
df["cost_diff"]       = df["contractor_cost"] - df["market_cost"]
df["pct_diff"]        = ((df["contractor_rate"] - df["market_rate"]) / df["market_rate"]) * 100
df["status"]          = df["pct_diff"].apply(lambda x: "Competitive" if x <= 0 else "Overpriced")

total_contractor = df["contractor_cost"].sum()
total_market     = df["market_cost"].sum()
total_diff       = total_contractor - total_market
overall_hike_pct = ((total_contractor - total_market) / total_market) * 100

df["contractor_contribution_pct"] = (df["contractor_cost"] / total_contractor) * 100
df["market_contribution_pct"]     = (df["market_cost"]     / total_market)     * 100

overpriced   = df[df["status"] == "Overpriced"].sort_values("pct_diff", ascending=False)
competitive  = df[df["status"] == "Competitive"]
top_cost_item = df.loc[df["contractor_cost"].idxmax()]

print(f"\n  {len(df)} BOQ items loaded")
print(f"  Contractor Total : Rs {total_contractor:,.0f}")
print(f"  Market Total     : Rs {total_market:,.0f}")
print(f"  Difference       : Rs {total_diff:,.0f}  ({overall_hike_pct:.2f}% hike)\n")

# ─────────────────────────────────────────────────────────
# 3. CHARTS
# ─────────────────────────────────────────────────────────
BG     = "#0B1120"
CARD   = "#111827"
ACCENT = "#3B82F6"   # blue
GREEN  = "#10B981"
RED    = "#EF4444"
YELLOW = "#F59E0B"
WHITE  = "#F1F5F9"
GRAY   = "#64748B"
LGRAY  = "#1E293B"

PALETTE = ["#3B82F6","#10B981","#F59E0B","#EF4444","#8B5CF6",
           "#06B6D4","#EC4899","#84CC16","#F97316","#14B8A6"]

fig = plt.figure(figsize=(24, 28))
fig.patch.set_facecolor(BG)
gs  = GridSpec(4, 2, figure=fig, hspace=0.52, wspace=0.35,
               left=0.07, right=0.95, top=0.95, bottom=0.04)

fmt_inr = FuncFormatter(lambda x, _: f"Rs {x:,.0f}")

items     = df["item"].tolist()
x         = np.arange(len(items))
bar_w     = 0.38

# ── A: Material Cost Comparison (grouped bar) ────────────
ax1 = fig.add_subplot(gs[0, :])
ax1.set_facecolor(CARD)
b1 = ax1.bar(x - bar_w/2, df["contractor_cost"], bar_w,
             label="Contractor Cost", color=ACCENT, alpha=0.92, edgecolor=BG, linewidth=0.8)
b2 = ax1.bar(x + bar_w/2, df["market_cost"],     bar_w,
             label="Market Benchmark Cost", color=GREEN, alpha=0.92, edgecolor=BG, linewidth=0.8)

for bar in b1:
    ax1.text(bar.get_x() + bar.get_width()/2, bar.get_height() + 800,
             f"Rs {bar.get_height():,.0f}", ha='center', color=ACCENT,
             fontsize=7.5, fontweight='bold', rotation=45)
for bar in b2:
    ax1.text(bar.get_x() + bar.get_width()/2, bar.get_height() + 800,
             f"Rs {bar.get_height():,.0f}", ha='center', color=GREEN,
             fontsize=7.5, fontweight='bold', rotation=45)

ax1.set_xticks(x)
ax1.set_xticklabels(items, color=WHITE, fontsize=10, fontweight='bold')
ax1.set_ylabel("Cost (Rs)", color=GRAY, fontsize=10)
ax1.set_title("MATERIAL COST COMPARISON  –  Contractor vs Market Benchmark",
              color=WHITE, fontsize=13, fontweight="bold", pad=14)
ax1.tick_params(colors=WHITE, labelsize=9)
ax1.spines[:].set_color(LGRAY)
ax1.yaxis.set_major_formatter(fmt_inr)
ax1.set_ylim(0, max(df["contractor_cost"].max(), df["market_cost"].max()) * 1.25)
ax1.legend(fontsize=10, facecolor=LGRAY, edgecolor=ACCENT,
           labelcolor=WHITE, framealpha=0.9)
ax1.set_facecolor(CARD)
ax1.tick_params(axis='y', colors=GRAY)

# ── B: % Price Difference per Item ──────────────────────
ax2 = fig.add_subplot(gs[1, 0])
ax2.set_facecolor(CARD)
bar_colors = [GREEN if v <= 0 else RED for v in df["pct_diff"]]
bars2 = ax2.bar(range(len(items)), df["pct_diff"], color=bar_colors,
                edgecolor=BG, linewidth=0.8, width=0.6)
for bar, val in zip(bars2, df["pct_diff"]):
    ypos = bar.get_height() + 0.08 if val >= 0 else bar.get_height() - 0.4
    ax2.text(bar.get_x() + bar.get_width()/2, ypos,
             f"{val:+.1f}%", ha='center', color=WHITE, fontsize=9, fontweight='bold')
ax2.axhline(0, color=YELLOW, linewidth=1.2, linestyle='--', alpha=0.7)
ax2.set_xticks(range(len(items)))
ax2.set_xticklabels(items, rotation=35, ha='right', color=WHITE, fontsize=8.5)
ax2.set_ylabel("% Difference from Market", color=GRAY, fontsize=9)
ax2.set_title("PRICING ANALYSIS\n(+) Overpriced  |  (-) Below Market",
              color=WHITE, fontsize=12, fontweight="bold", pad=10)
ax2.tick_params(colors=GRAY); ax2.spines[:].set_color(LGRAY)
over_patch  = mpatches.Patch(color=RED,   label="Overpriced")
comp_patch  = mpatches.Patch(color=GREEN, label="Competitive")
ax2.legend(handles=[over_patch, comp_patch], fontsize=9,
           facecolor=LGRAY, edgecolor=ACCENT, labelcolor=WHITE)

# ── C: Total Project Cost Comparison ────────────────────
ax3 = fig.add_subplot(gs[1, 1])
ax3.set_facecolor(CARD)
totals = [total_contractor, total_market]
labels = ["Contractor\nTotal", "Market\nBenchmark"]
t_colors = [ACCENT, GREEN]
bars3 = ax3.bar(labels, totals, color=t_colors, edgecolor=BG, width=0.45,
                linewidth=0.8)
for bar, val in zip(bars3, totals):
    ax3.text(bar.get_x() + bar.get_width()/2, bar.get_height() + 2000,
             f"Rs {val:,.0f}", ha='center', color=WHITE, fontsize=12, fontweight='bold')

# Annotate difference
ax3.annotate("", xy=(1, total_market + (total_diff * 0.5)),
             xytext=(0, total_market + (total_diff * 0.5)),
             arrowprops=dict(arrowstyle='<->', color=YELLOW, lw=2))
ax3.text(0.5, total_market + (total_diff * 0.55),
         f"Rs {total_diff:,.0f}\n({overall_hike_pct:.1f}% hike)",
         ha='center', color=YELLOW, fontsize=11, fontweight='bold')

ax3.set_ylabel("Total Cost (Rs)", color=GRAY, fontsize=10)
ax3.set_title("TOTAL PROJECT COST COMPARISON",
              color=WHITE, fontsize=12, fontweight="bold", pad=10)
ax3.tick_params(colors=WHITE); ax3.spines[:].set_color(LGRAY)
ax3.yaxis.set_major_formatter(fmt_inr)
ax3.set_ylim(0, max(totals) * 1.25)

# ── D: Cost Contribution Pie (Contractor) ────────────────
ax4 = fig.add_subplot(gs[2, 0])
ax4.set_facecolor(BG)
pie_colors = PALETTE[:len(df)]
wedges, _, autotexts = ax4.pie(
    df["contractor_cost"], labels=None,
    autopct=lambda p: f"{p:.1f}%" if p >= 4 else "",
    colors=pie_colors, startangle=140, pctdistance=0.78,
    wedgeprops=dict(linewidth=1.6, edgecolor=BG, width=0.70))
for at in autotexts:
    at.set_color(WHITE); at.set_fontsize(8.5); at.set_fontweight("bold")
ax4.add_patch(plt.Circle((0,0), 0.46, color=BG))
ax4.text(0,  0.10, f"Rs {total_contractor:,.0f}", ha='center',
         color=ACCENT, fontsize=10, fontweight='bold')
ax4.text(0, -0.15, "Contractor Total", ha='center', color=GRAY, fontsize=8)
ax4.set_title("COST CONTRIBUTION\n(Contractor Pricing)",
              color=WHITE, fontsize=12, fontweight="bold", pad=12)
patches = [mpatches.Patch(color=pie_colors[i],
           label=f"{items[i]}  ({df['contractor_contribution_pct'].iloc[i]:.1f}%)")
           for i in range(len(items))]
ax4.legend(handles=patches, loc="lower center", bbox_to_anchor=(0.5, -0.28),
           ncol=2, fontsize=7.5, facecolor=CARD, edgecolor=ACCENT,
           labelcolor=WHITE, framealpha=0.9, handlelength=1.2)

# ── E: Overpriced vs Competitive Status ──────────────────
ax5 = fig.add_subplot(gs[2, 1])
ax5.set_facecolor(CARD)
status_colors = [RED if s == "Overpriced" else GREEN for s in df["status"]]
bars5 = ax5.barh(df["item"][::-1], df["cost_diff"][::-1],
                 color=status_colors[::-1], edgecolor=BG, height=0.6)
for bar, val in zip(bars5, df["cost_diff"][::-1]):
    xpos = bar.get_width() + 200 if val >= 0 else bar.get_width() - 200
    align = 'left' if val >= 0 else 'right'
    ax5.text(xpos, bar.get_y() + bar.get_height()/2,
             f"Rs {abs(val):,.0f}", va='center', color=WHITE,
             fontsize=8.5, fontweight='bold', ha=align)
ax5.axvline(0, color=YELLOW, linewidth=1.2, linestyle='--', alpha=0.8)
ax5.set_xlabel("Extra Cost vs Market (Rs)", color=GRAY, fontsize=9)
ax5.set_title("EXTRA COST PER ITEM vs MARKET\n(Red = Overpriced  |  Green = Competitive)",
              color=WHITE, fontsize=12, fontweight="bold", pad=10)
ax5.tick_params(colors=WHITE, labelsize=9)
ax5.spines[:].set_color(LGRAY)
ax5.xaxis.set_major_formatter(fmt_inr)

# ── F: INSIGHTS SUMMARY PANEL ────────────────────────────
ax6 = fig.add_subplot(gs[3, :])
ax6.set_facecolor(CARD); ax6.axis('off')

n_over = len(overpriced); n_comp = len(competitive)
insights = [
    ("OVERPRICED ITEMS",    f"{n_over} of {len(df)} materials",
     f"Extra: Rs {overpriced['cost_diff'].sum():,.0f}", RED),
    ("COMPETITIVE ITEMS",   f"{n_comp} of {len(df)} materials",
     "At or below market rate", GREEN),
    ("HIGHEST COST ITEM",   top_cost_item["item"],
     f"Rs {top_cost_item['contractor_cost']:,.0f}  ({top_cost_item['contractor_contribution_pct']:.1f}% of total)", YELLOW),
    ("BIGGEST OVERCHARGE",  overpriced.iloc[0]["item"] if n_over > 0 else "None",
     f"+{overpriced.iloc[0]['pct_diff']:.1f}% above market" if n_over > 0 else "All items fair", RED),
    ("CONTRACTOR TOTAL",    f"Rs {total_contractor:,.0f}", "", ACCENT),
    ("MARKET TOTAL",        f"Rs {total_market:,.0f}",
     f"You save Rs {total_diff:,.0f}  ({overall_hike_pct:.1f}% hike)", GREEN),
]
xs = np.linspace(0.05, 0.95, len(insights))
for x_pos, (label, val, sub, color) in zip(xs, insights):
    ax6.text(x_pos, 0.84, label,  ha='center', color=GRAY,  fontsize=8.5,
             fontweight='bold', transform=ax6.transAxes)
    ax6.text(x_pos, 0.54, val,    ha='center', color=color, fontsize=10.5,
             fontweight='bold', transform=ax6.transAxes)
    if sub:
        ax6.text(x_pos, 0.22, sub, ha='center', color=GRAY, fontsize=8,
                 transform=ax6.transAxes)
ax6.set_title("SMART BOQ INSIGHTS SUMMARY", color=WHITE, fontsize=12,
              fontweight='bold', pad=8)
for spine in ax6.spines.values():
    spine.set_edgecolor(ACCENT); spine.set_linewidth(1.5)

fig.suptitle("SMART BOQ COST CALCULATOR  ·  MARKET BENCHMARKING ANALYSIS",
             color=WHITE, fontsize=17, fontweight="bold", y=0.975)
fig.text(0.5, 0.005,
         f"Contractor Total: Rs {total_contractor:,.0f}   |   "
         f"Market Total: Rs {total_market:,.0f}   |   "
         f"Overall Hike: {overall_hike_pct:.2f}%   |   "
         f"Extra Paid: Rs {total_diff:,.0f}",
         ha='center', color=GRAY, fontsize=9, style='italic')

plt.savefig(OUT_CHART, dpi=150, bbox_inches='tight', facecolor=BG)
plt.close()
print(f"  Charts saved -> {OUT_CHART}")

# ─────────────────────────────────────────────────────────
# 4. EXCEL OUTPUT
# ─────────────────────────────────────────────────────────
wb = Workbook()

# Styles
TIT_F  = PatternFill("solid", fgColor="0A1628")
HDR_F  = PatternFill("solid", fgColor="1D4ED8")
ALT_F  = PatternFill("solid", fgColor="EFF6FF")
WHT_F  = PatternFill("solid", fgColor="FFFFFF")
RED_F  = PatternFill("solid", fgColor="FEE2E2")
GRN_F  = PatternFill("solid", fgColor="D1FAE5")
YLW_F  = PatternFill("solid", fgColor="FEF9C3")
SUB_F  = PatternFill("solid", fgColor="1E3A5F")
TOT_F  = PatternFill("solid", fgColor="1D4ED8")

TIT_FN  = Font(name="Arial", bold=True, color="60A5FA", size=14)
HDR_FN  = Font(name="Arial", bold=True, color="FFFFFF", size=11)
BOLD_FN = Font(name="Arial", bold=True, size=10)
REG_FN  = Font(name="Arial", size=10)
RED_FN  = Font(name="Arial", bold=True, color="DC2626", size=10)
GRN_FN  = Font(name="Arial", bold=True, color="059669", size=10)
YLW_FN  = Font(name="Arial", bold=True, color="92400E", size=10)

CTR = Alignment(horizontal="center", vertical="center", wrap_text=True)
LFT = Alignment(horizontal="left",   vertical="center", wrap_text=True)
th  = Side(style="thin", color="CBD5E1")
BDR = Border(left=th, right=th, top=th, bottom=th)

def sc(cell, fill=None, font=None, align=CTR):
    if fill: cell.fill = fill
    if font: cell.font = font
    cell.alignment = align
    cell.border    = BDR

# ── Sheet 1: BOQ Analysis ────────────────────────────────
ws1 = wb.active; ws1.title = "BOQ Analysis"
ws1.sheet_view.showGridLines = False
ws1.freeze_panes = "A5"

ws1.merge_cells("A1:K1")
ws1["A1"] = "SMART BOQ COST CALCULATOR - MARKET BENCHMARKING ANALYSIS"
sc(ws1["A1"], TIT_F, TIT_FN); ws1.row_dimensions[1].height = 32

ws1.merge_cells("A2:K2")
ws1["A2"] = (f"Contractor Total: Rs {total_contractor:,.0f}   |   "
             f"Market Total: Rs {total_market:,.0f}   |   "
             f"Overall Hike: {overall_hike_pct:.2f}%   |   "
             f"Extra Cost: Rs {total_diff:,.0f}")
sc(ws1["A2"], SUB_F, Font(name="Arial", color="BAE6FD", size=9, italic=True))
ws1.row_dimensions[2].height = 20

ws1.merge_cells("A3:K3")
ws1["A3"] = ("Competitive = Contractor Rate <= Market Rate   |   "
             "Overpriced = Contractor Rate > Market Rate   |   "
             "% Diff = (Contractor Rate - Market Rate) / Market Rate x 100")
sc(ws1["A3"], PatternFill("solid", fgColor="0F172A"),
   Font(name="Arial", color="94A3B8", size=8.5, italic=True))
ws1.row_dimensions[3].height = 18

headers = ["Sr No.", "Item", "Quantity", "Unit",
           "Contractor\nRate (Rs)", "Market\nRate (Rs)",
           "Contractor\nCost (Rs)", "Market\nCost (Rs)",
           "Cost\nDiff (Rs)", "% Diff", "Status"]
for c, h in enumerate(headers, 1):
    cell = ws1.cell(row=4, column=c, value=h)
    sc(cell, HDR_F, HDR_FN); ws1.row_dimensions[4].height = 40

for r, row in df.iterrows():
    er   = r + 5
    over = row["status"] == "Overpriced"
    fill = RED_F if over else GRN_F
    fnt  = RED_FN if over else GRN_FN
    base = ALT_F if er % 2 == 0 else WHT_F

    vals = [int(row["sr_no"]), row["item"], row["quantity"], row["unit"],
            row["contractor_rate"], row["market_rate"],
            row["contractor_cost"], row["market_cost"],
            row["cost_diff"], f"{row['pct_diff']:+.2f}%", row["status"]]
    for c, v in enumerate(vals, 1):
        cell = ws1.cell(row=er, column=c, value=v)
        if c in [10, 11]:
            cell.fill = fill; cell.font = fnt
        else:
            cell.fill = base; cell.font = BOLD_FN if c <= 2 else REG_FN
        cell.border = BDR; cell.alignment = CTR
        if c in [5, 6, 7, 8, 9]:
            cell.number_format = '#,##0.00'
    ws1.row_dimensions[er].height = 22

# Totals row
tr = len(df) + 5
ws1.merge_cells(f"A{tr}:F{tr}")
sc(ws1.cell(row=tr, column=1, value="PROJECT TOTAL"), TOT_F, HDR_FN)
for c, v, fmt in [(7, total_contractor, '#,##0.00'),
                  (8, total_market,     '#,##0.00'),
                  (9, total_diff,       '#,##0.00'),
                  (10, f"{overall_hike_pct:.2f}%", '@'),
                  (11, f"{'OVERPRICED' if overall_hike_pct>0 else 'COMPETITIVE'}", '@')]:
    cell = ws1.cell(row=tr, column=c, value=v)
    sc(cell, TOT_F, HDR_FN)
ws1.row_dimensions[tr].height = 26

col_widths = [8, 22, 12, 8, 16, 14, 18, 16, 14, 10, 14]
for i, w in enumerate(col_widths, 1):
    ws1.column_dimensions[get_column_letter(i)].width = w

# ── Sheet 2: Cost Contribution ────────────────────────────
ws2 = wb.create_sheet("Cost Contribution")
ws2.sheet_view.showGridLines = False

ws2.merge_cells("A1:F1")
ws2["A1"] = "COST CONTRIBUTION ANALYSIS"
sc(ws2["A1"], TIT_F, TIT_FN); ws2.row_dimensions[1].height = 32

for c, h in enumerate(["Item", "Contractor Cost (Rs)",
                        "Market Cost (Rs)", "Contractor Share (%)",
                        "Market Share (%)", "Rank"], 1):
    sc(ws2.cell(row=3, column=c, value=h), HDR_F, HDR_FN)
ws2.row_dimensions[3].height = 30

contrib_sorted = df.sort_values("contractor_cost", ascending=False).reset_index(drop=True)
for r, row in contrib_sorted.iterrows():
    er   = r + 4
    fill = ALT_F if er % 2 == 0 else WHT_F
    fnt  = BOLD_FN if r == 0 else REG_FN
    for c, v in enumerate([row["item"], int(row["contractor_cost"]),
                            int(row["market_cost"]),
                            f"{row['contractor_contribution_pct']:.2f}%",
                            f"{row['market_contribution_pct']:.2f}%",
                            r + 1], 1):
        cell = ws2.cell(row=er, column=c, value=v)
        cell.fill=fill; cell.font=fnt; cell.border=BDR; cell.alignment=CTR
    ws2.row_dimensions[er].height = 22

# Totals
ttr = len(df) + 4
for c, v in enumerate(["TOTAL", int(total_contractor), int(total_market), "100.00%", "100.00%", ""], 1):
    sc(ws2.cell(row=ttr, column=c, value=v), TOT_F, HDR_FN)
ws2.row_dimensions[ttr].height = 24

for i, w in enumerate([22, 20, 18, 18, 16, 8], 1):
    ws2.column_dimensions[get_column_letter(i)].width = w

# ── Sheet 3: Insights ─────────────────────────────────────
ws3 = wb.create_sheet("Insights & Recommendations")
ws3.sheet_view.showGridLines = False

ws3.merge_cells("A1:D1")
ws3["A1"] = "SMART BOQ INSIGHTS & RECOMMENDATIONS"
sc(ws3["A1"], TIT_F, TIT_FN); ws3.row_dimensions[1].height = 32

# KPI boxes
kpis = [
    ("Contractor Total",        f"Rs {total_contractor:,.0f}", HDR_F, HDR_FN),
    ("Market Benchmark Total",  f"Rs {total_market:,.0f}",     PatternFill("solid", fgColor="065F46"), Font(name="Arial", bold=True, color="FFFFFF", size=11)),
    ("Extra Cost (Contractor)", f"Rs {total_diff:,.0f}",       PatternFill("solid", fgColor="7F1D1D"), Font(name="Arial", bold=True, color="FFFFFF", size=11)),
    ("Overall Price Hike",      f"{overall_hike_pct:.2f}%",    PatternFill("solid", fgColor="78350F"), Font(name="Arial", bold=True, color="FFFFFF", size=11)),
]
for r, (label, val, fill, font) in enumerate(kpis, 3):
    ws3.merge_cells(f"A{r}:B{r}"); ws3.merge_cells(f"C{r}:D{r}")
    sc(ws3.cell(row=r, column=1, value=label), fill, Font(name="Arial", bold=True, color="CCDDFF", size=10))
    sc(ws3.cell(row=r, column=3, value=val),   fill, font)
    ws3.row_dimensions[r].height = 28

# Overpriced items
sec = len(kpis) + 4
ws3.merge_cells(f"A{sec}:D{sec}")
sc(ws3.cell(row=sec, column=1, value="OVERPRICED ITEMS (Contractor > Market)"), HDR_F, HDR_FN)
ws3.row_dimensions[sec].height = 26

for c, h in enumerate(["Item","Contractor Rate","Market Rate","% Overpriced"], 1):
    sc(ws3.cell(row=sec+1, column=c, value=h),
       PatternFill("solid", fgColor="1E3A5F"),
       Font(name="Arial", bold=True, color="FFFFFF", size=10))
for r2, (_, row) in enumerate(overpriced.iterrows()):
    er = sec + 2 + r2
    fill = RED_F if r2 % 2 == 0 else PatternFill("solid", fgColor="FEE2E2")
    for c, v in enumerate([row["item"], f"Rs {row['contractor_rate']:,.2f}",
                            f"Rs {row['market_rate']:,.2f}",
                            f"+{row['pct_diff']:.2f}%"], 1):
        cell = ws3.cell(row=er, column=c, value=v)
        cell.fill=fill; cell.font=RED_FN; cell.border=BDR; cell.alignment=CTR
    ws3.row_dimensions[er].height = 22

# Competitive items
sec2 = sec + len(overpriced) + 4
ws3.merge_cells(f"A{sec2}:D{sec2}")
sc(ws3.cell(row=sec2, column=1, value="COMPETITIVE ITEMS (Contractor <= Market)"),
   PatternFill("solid", fgColor="065F46"), HDR_FN)
ws3.row_dimensions[sec2].height = 26

for c, h in enumerate(["Item","Contractor Rate","Market Rate","% Diff"], 1):
    sc(ws3.cell(row=sec2+1, column=c, value=h),
       PatternFill("solid", fgColor="064E3B"),
       Font(name="Arial", bold=True, color="FFFFFF", size=10))
for r3, (_, row) in enumerate(competitive.iterrows()):
    er = sec2 + 2 + r3
    fill = GRN_F if r3 % 2 == 0 else PatternFill("solid", fgColor="D1FAE5")
    for c, v in enumerate([row["item"], f"Rs {row['contractor_rate']:,.2f}",
                            f"Rs {row['market_rate']:,.2f}",
                            f"{row['pct_diff']:.2f}%"], 1):
        cell = ws3.cell(row=er, column=c, value=v)
        cell.fill=fill; cell.font=GRN_FN; cell.border=BDR; cell.alignment=CTR
    ws3.row_dimensions[er].height = 22

# Recommendation text
rr = sec2 + len(competitive) + 4
ws3.merge_cells(f"A{rr}:D{rr}")
sc(ws3.cell(row=rr, column=1, value="RECOMMENDATIONS"), HDR_F, HDR_FN)
ws3.row_dimensions[rr].height = 26

recs = [
    (f"Negotiate on {overpriced.iloc[0]['item']} — highest overcharge at "
     f"+{overpriced.iloc[0]['pct_diff']:.1f}% above market rate." if n_over > 0 else
     "All items are competitively priced — contractor pricing is fair."),
    (f"Top cost driver is '{top_cost_item['item']}' contributing "
     f"{top_cost_item['contractor_contribution_pct']:.1f}% of total project cost. "
     f"Prioritise this in negotiation."),
    (f"Overall contractor quote is {overall_hike_pct:.2f}% above market benchmark. "
     f"Equivalent to Rs {total_diff:,.0f} in extra spending."),
    (f"{n_comp} out of {len(df)} items are competitively priced — "
     f"focus negotiation on the {n_over} overpriced items only."),
]
for i, rec in enumerate(recs):
    r = rr + 1 + i
    ws3.merge_cells(f"A{r}:D{r}")
    fill = ALT_F if i % 2 == 0 else WHT_F
    cell = ws3.cell(row=r, column=1, value=f"  {i+1}. {rec}")
    cell.fill=fill; cell.font=BOLD_FN; cell.border=BDR; cell.alignment=LFT
    ws3.row_dimensions[r].height = 30

for i in range(1, 5):
    ws3.column_dimensions[get_column_letter(i)].width = [22, 20, 18, 16][i-1]

wb.save(OUT_EXCEL)
print(f"  Excel saved  -> {OUT_EXCEL}")

# ─────────────────────────────────────────────────────────
# 5. TERMINAL SUMMARY
# ─────────────────────────────────────────────────────────
print(f"\n{'='*80}")
print(f"  SMART BOQ ANALYSIS RESULTS")
print(f"  {'Item':<22} {'Qty':>6}  {'C.Rate':>8}  {'M.Rate':>8}  "
      f"{'C.Cost':>10}  {'M.Cost':>10}  {'%Diff':>7}  Status")
print("  " + "-"*80)
for _, row in df.iterrows():
    print(f"  {row['item']:<22} {int(row['quantity']):>6}  "
          f"{row['contractor_rate']:>8,.0f}  {row['market_rate']:>8,.0f}  "
          f"{row['contractor_cost']:>10,.0f}  {row['market_cost']:>10,.0f}  "
          f"{row['pct_diff']:>+6.1f}%  {row['status']}")
print("  " + "-"*80)
print(f"  {'TOTAL':<22} {'':>6}  {'':>8}  {'':>8}  "
      f"{total_contractor:>10,.0f}  {total_market:>10,.0f}  "
      f"{overall_hike_pct:>+6.1f}%  {'OVERPRICED' if overall_hike_pct>0 else 'COMPETITIVE'}")
print(f"\n  Extra cost vs market: Rs {total_diff:,.0f}  |  Overall hike: {overall_hike_pct:.2f}%")
print(f"  Overpriced items: {n_over}  |  Competitive items: {n_comp}")
print(f"{'='*80}\n")
