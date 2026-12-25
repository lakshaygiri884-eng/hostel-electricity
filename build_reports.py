from pathlib import Path
from datetime import datetime
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, Reference
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import inch
from reportlab.lib.enums import TA_LEFT, TA_CENTER, TA_RIGHT
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, Image as RLImage,
    PageBreak, HRFlowable, KeepTogether
)

# Project metadata
STUDENT_NAME = "Lakshay Giri"
ADMISSION_NO = "2026B15310189"
STUDENT_LABEL = "Student 16"
PROJECT_TITLE = "Hostel Electricity Usage Analyzer"
TARIFF_RATE = 8  # Illustrative flat rate: Rs. 8 per unit
REPO_URL = "https://github.com/lakshaygiri884-eng/hostel-electricity"
REPORT_DATE = "25 December 2026"

BASE_DIR = Path(__file__).resolve().parent
DATA_FILE = BASE_DIR / "Student_16_dataset.csv"
OUTPUT_DIR = BASE_DIR / "output"
CHARTS_DIR = BASE_DIR / "charts"
OUTPUT_DIR.mkdir(exist_ok=True)
CHARTS_DIR.mkdir(exist_ok=True)

# Color palette (clean navy + teal + amber academic theme)
NAVY = "#1B365D"
TEAL = "#008080"
STEEL = "#3B6E8C"
AMBER = "#D97706"
CORAL = "#C0392B"
GREEN = "#2E7D32"
LIGHT_BG = "#F2F6FA"
BORDER_HEX = "#CBD5E1"
TEXT_DARK = "#1E293B"
TEXT_MUTED = "#475569"

BLOCK_COLORS = {"A": "#1B365D", "B": "#008080", "C": "#D97706"}


def analyze_data():
    raw_df = pd.read_csv(DATA_FILE)
    df = raw_df.copy()
    df["Units_Per_Occupant"] = (df["Units_Used"] / df["Occupants"]).round(2)
    df["Estimated_Bill_INR"] = df["Units_Used"] * TARIFF_RATE

    categories = []
    for u in df["Units_Used"]:
        if u >= 400:
            categories.append("High")
        elif u >= 200:
            categories.append("Medium")
        else:
            categories.append("Low")
    df["Usage_Category"] = categories

    units_arr = df["Units_Used"].to_numpy()
    occ_arr = df["Occupants"].to_numpy()
    upo_arr = df["Units_Per_Occupant"].to_numpy()

    stats = {
        "total_rooms": int(df.shape[0]),
        "total_cols": int(raw_df.shape[1]),
        "missing_values": int(raw_df.isnull().sum().sum()),
        "duplicate_rows": int(raw_df.duplicated().sum()),
        "total_units": int(np.sum(units_arr)),
        "mean_units": round(float(np.mean(units_arr)), 2),
        "median_units": round(float(np.median(units_arr)), 2),
        "max_units": int(np.max(units_arr)),
        "min_units": int(np.min(units_arr)),
        "std_units": round(float(np.std(units_arr)), 2),
        "total_occupants": int(np.sum(occ_arr)),
        "mean_occupants": round(float(np.mean(occ_arr)), 2),
        "max_occupants": int(np.max(occ_arr)),
        "min_occupants": int(np.min(occ_arr)),
        "mean_upo": round(float(np.mean(upo_arr)), 2),
        "max_upo": round(float(np.max(upo_arr)), 2),
        "min_upo": round(float(np.min(upo_arr)), 2),
        "weighted_upo": round(float(np.sum(units_arr) / np.sum(occ_arr)), 2),
        "total_bill": int(df["Estimated_Bill_INR"].sum()),
    }

    final_df = df.sort_values(by="Units_Used", ascending=False).reset_index(drop=True)
    high_df = df[df["Units_Used"] >= 400].sort_values(by="Units_Used", ascending=False).reset_index(drop=True)
    above_avg_upo_df = df[df["Units_Per_Occupant"] > stats["mean_upo"]].sort_values(
        by="Units_Per_Occupant", ascending=False
    ).reset_index(drop=True)

    block_summary = df.groupby("Block", as_index=False).agg(
        Total_Rooms=("Room_ID", "count"),
        Total_Occupants=("Occupants", "sum"),
        Total_Units=("Units_Used", "sum"),
        Avg_Units_Per_Room=("Units_Used", "mean"),
        Max_Room_Units=("Units_Used", "max"),
        Min_Room_Units=("Units_Used", "min"),
        Avg_Room_Units_Per_Occupant=("Units_Per_Occupant", "mean"),
        Total_Estimated_Bill_INR=("Estimated_Bill_INR", "sum"),
    )
    block_summary["Overall_Units_Per_Occupant"] = (
        block_summary["Total_Units"] / block_summary["Total_Occupants"]
    ).round(2)
    block_summary["Avg_Units_Per_Room"] = block_summary["Avg_Units_Per_Room"].round(2)
    block_summary["Avg_Room_Units_Per_Occupant"] = block_summary["Avg_Room_Units_Per_Occupant"].round(2)
    block_summary = block_summary.sort_values(by="Avg_Units_Per_Room", ascending=False).reset_index(drop=True)

    cat_counts = (
        df["Usage_Category"]
        .value_counts()
        .reindex(["High", "Medium", "Low"], fill_value=0)
        .reset_index()
    )
    cat_counts.columns = ["Usage_Category", "Room_Count"]

    key_rooms = {
        "highest_total": df.loc[df["Units_Used"].idxmax()],
        "lowest_total": df.loc[df["Units_Used"].idxmin()],
        "highest_upo": df.loc[df["Units_Per_Occupant"].idxmax()],
        "lowest_upo": df.loc[df["Units_Per_Occupant"].idxmin()],
    }

    return raw_df, df, final_df, high_df, above_avg_upo_df, block_summary, cat_counts, stats, key_rooms


def generate_charts(df, block_summary, cat_counts, stats):
    plt.rcParams.update({
        "font.family": "DejaVu Sans",
        "axes.spines.top": False,
        "axes.spines.right": False,
        "axes.edgecolor": "#CBD5E1",
        "axes.grid": True,
        "grid.alpha": 0.3,
        "grid.linestyle": "--",
    })

    # Chart 1: Block comparison (3 subplots)
    bs_alpha = block_summary.sort_values("Block")
    blocks = bs_alpha["Block"].tolist()
    labels = [f"Block {b}\n({r} rooms)" for b, r in zip(blocks, bs_alpha["Total_Rooms"])]
    bar_colors = [BLOCK_COLORS[b] for b in blocks]

    fig, axes = plt.subplots(1, 3, figsize=(11, 3.8), dpi=200)
    fig.patch.set_facecolor("white")

    metrics = [
        ("Total_Units", "Total Units Used", "Units", False),
        ("Avg_Units_Per_Room", "Avg Units per Room", "Units / Room", True),
        ("Overall_Units_Per_Occupant", "Overall Units per Occupant", "Units / Occupant", True),
    ]
    for ax, (col, title, ylabel, is_float) in zip(axes, metrics):
        vals = bs_alpha[col].tolist()
        bars = ax.bar(labels, vals, color=bar_colors, width=0.58, zorder=3)
        ax.set_title(title, fontsize=11, fontweight="bold", color=NAVY, pad=10)
        ax.set_ylabel(ylabel, fontsize=9, color=TEXT_MUTED)
        ax.set_ylim(0, max(vals) * 1.24)
        ax.tick_params(axis="x", labelsize=9)
        ax.tick_params(axis="y", labelsize=8)
        for bar, v in zip(bars, vals):
            txt = f"{v:.2f}" if is_float else f"{int(v):,}"
            ax.text(
                bar.get_x() + bar.get_width() / 2,
                bar.get_height() + max(vals) * 0.03,
                txt,
                ha="center", va="bottom", fontsize=9, fontweight="bold", color=TEXT_DARK,
            )

    fig.suptitle(
        "Hostel Block-by-Block Electricity Usage Comparison (Blocks A, B & C)",
        fontsize=13, fontweight="bold", color=NAVY, y=1.02
    )
    plt.tight_layout()
    c1 = CHARTS_DIR / "block_comparison.png"
    fig.savefig(c1, bbox_inches="tight", dpi=200)
    plt.close(fig)

    # Chart 2: Top 10 rooms by Units per Occupant
    top10 = df.sort_values("Units_Per_Occupant", ascending=False).head(10).iloc[::-1]
    fig, ax = plt.subplots(figsize=(9.5, 4.4), dpi=200)
    fig.patch.set_facecolor("white")
    y_labels = [f"{r} (Blk {b}, {o} occ)" for r, b, o in zip(top10["Room_ID"], top10["Block"], top10["Occupants"])]
    c_list = [BLOCK_COLORS[b] for b in top10["Block"]]
    bars = ax.barh(y_labels, top10["Units_Per_Occupant"], color=c_list, height=0.66, zorder=3)
    ax.axvline(stats["mean_upo"], color=CORAL, linestyle="--", linewidth=1.6, zorder=4,
               label=f"Room Average ({stats['mean_upo']:.2f} units/occ)")
    ax.set_xlabel("Units per Occupant", fontsize=10, fontweight="bold", color=TEXT_DARK)
    ax.set_title("Top 10 Rooms by Electricity Units per Occupant", fontsize=12.5, fontweight="bold", color=NAVY, pad=10)
    ax.set_xlim(0, top10["Units_Per_Occupant"].max() * 1.18)
    for bar, v in zip(bars, top10["Units_Per_Occupant"]):
        ax.text(v + 5, bar.get_y() + bar.get_height() / 2, f"{v:.2f}",
                va="center", fontsize=8.5, fontweight="bold", color=TEXT_DARK)

    from matplotlib.patches import Patch
    legend_handles = [
        Patch(color=BLOCK_COLORS["A"], label="Block A"),
        Patch(color=BLOCK_COLORS["B"], label="Block B"),
        Patch(color=BLOCK_COLORS["C"], label="Block C"),
    ]
    handles, lbls = ax.get_legend_handles_labels()
    ax.legend(handles=handles + legend_handles, loc="lower right", fontsize=8.5, frameon=True, facecolor="white")
    plt.tight_layout()
    c2 = CHARTS_DIR / "units_per_occupant_top_rooms.png"
    fig.savefig(c2, bbox_inches="tight", dpi=200)
    plt.close(fig)

    # Chart 3: All 30 rooms total usage + Usage Category counts
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(11, 4.1), dpi=200, gridspec_kw={"width_ratios": [2.25, 1]})
    fig.patch.set_facecolor("white")

    sorted_rooms = df.sort_values("Units_Used", ascending=False)
    r_colors = [BLOCK_COLORS[b] for b in sorted_rooms["Block"]]
    ax1.bar(range(len(sorted_rooms)), sorted_rooms["Units_Used"], color=r_colors, width=0.72, zorder=3)
    ax1.axhline(stats["mean_units"], color=CORAL, linestyle="--", linewidth=1.4, zorder=4, label=f"Mean ({stats['mean_units']} units)")
    ax1.axhline(400, color=AMBER, linestyle=":", linewidth=1.6, zorder=4, label="High threshold (400 units)")
    ax1.set_xticks(range(len(sorted_rooms)))
    ax1.set_xticklabels(sorted_rooms["Room_ID"], rotation=65, fontsize=7.5)
    ax1.set_ylabel("Total Units Used", fontsize=9.5, color=TEXT_DARK)
    ax1.set_title("Total Electricity Usage Across All 30 Rooms", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
    ax1.set_ylim(0, 610)
    handles, _ = ax1.get_legend_handles_labels()
    ax1.legend(handles=handles + legend_handles, loc="upper right", fontsize=7.3, ncol=3, frameon=True, facecolor="white")

    # Right subplot: Category counts
    cat_labels = ["High\n(400+ units)", "Medium\n(200–399)", "Low\n(<200 units)"]
    cat_vals = cat_counts["Room_Count"].tolist()
    cat_cols = [CORAL, AMBER, GREEN]
    bars2 = ax2.bar(cat_labels, cat_vals, color=cat_cols, width=0.58, zorder=3)
    ax2.set_ylabel("Number of Rooms", fontsize=9.5, color=TEXT_DARK)
    ax2.set_title("Rooms by Usage Category", fontsize=11.5, fontweight="bold", color=NAVY, pad=10)
    ax2.set_ylim(0, max(cat_vals) * 1.28)
    for bar, v in zip(bars2, cat_vals):
        pct = (v / stats["total_rooms"]) * 100
        ax2.text(bar.get_x() + bar.get_width() / 2, bar.get_height() + 0.35,
                 f"{v} rooms\n({pct:.0f}%)", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=TEXT_DARK)

    plt.tight_layout()
    c3 = CHARTS_DIR / "usage_distribution.png"
    fig.savefig(c3, bbox_inches="tight", dpi=200)
    plt.close(fig)

    return c1, c2, c3


def build_excel(raw_df, final_df, block_summary, cat_counts, stats, key_rooms):
    wb = Workbook()
    # Styles
    thin_side = Side(style="thin", color="CBD5E1")
    med_navy = Side(style="medium", color="1B365D")
    border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    title_fill = PatternFill("solid", fgColor="1B365D")
    sub_fill = PatternFill("solid", fgColor="E6EEF5")
    hdr_fill = PatternFill("solid", fgColor="264B77")
    zebra_fill = PatternFill("solid", fgColor="F5F8FB")
    high_fill = PatternFill("solid", fgColor="FDE8E8")
    med_fill = PatternFill("solid", fgColor="FEF3C7")
    low_fill = PatternFill("solid", fgColor="E6F4EA")
    kpi_fill = PatternFill("solid", fgColor="F0F7F7")

    # Sheet 1: Executive Summary
    ws1 = wb.active
    ws1.title = "Executive Summary"
    ws1.views.sheetView[0].showGridLines = True

    ws1.merge_cells("A1:F1")
    ws1["A1"] = f"{STUDENT_LABEL} — {PROJECT_TITLE}"
    ws1["A1"].font = Font(name="Calibri", size=17, bold=True, color="FFFFFF")
    ws1["A1"].fill = title_fill
    ws1["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws1.row_dimensions[1].height = 36

    ws1.merge_cells("A2:F2")
    ws1["A2"] = f"Student Name: {STUDENT_NAME}   |   Admission No: {ADMISSION_NO}   |   Date: {REPORT_DATE}"
    ws1["A2"].font = Font(name="Calibri", size=11, bold=True, color="1B365D")
    ws1["A2"].fill = sub_fill
    ws1["A2"].alignment = Alignment(horizontal="center", vertical="center")
    ws1.row_dimensions[2].height = 24

    # KPI Overview Table
    ws1.merge_cells("A4:C4")
    ws1["A4"] = "Overall Dataset & NumPy Summary"
    ws1["A4"].font = Font(name="Calibri", size=12, bold=True, color="FFFFFF")
    ws1["A4"].fill = hdr_fill
    ws1["A4"].alignment = Alignment(horizontal="left", vertical="center")

    ws1.merge_cells("D4:F4")
    ws1["D4"] = "Key Insights & Highlighted Rooms"
    ws1["D4"].font = Font(name="Calibri", size=12, bold=True, color="FFFFFF")
    ws1["D4"].fill = hdr_fill
    ws1["D4"].alignment = Alignment(horizontal="left", vertical="center")
    ws1.row_dimensions[4].height = 24

    left_metrics = [
        ("Total Rooms Analysed", stats["total_rooms"]),
        ("Total Occupants", stats["total_occupants"]),
        ("Missing Values / Duplicates", f"{stats['missing_values']} / {stats['duplicate_rows']}"),
        ("Total Electricity Used (Units)", stats["total_units"]),
        ("Average Units per Room (np.mean)", stats["mean_units"]),
        ("Median Units per Room (np.median)", stats["median_units"]),
        ("Std. Deviation of Units (np.std)", stats["std_units"]),
        ("Maximum / Minimum Room Units", f"{stats['max_units']} / {stats['min_units']}"),
        ("Weighted Overall Units/Occupant", stats["weighted_upo"]),
        ("Est. Total Bill (@ Rs. 8/unit)", f"Rs. {stats['total_bill']:,}"),
    ]

    ht = key_rooms["highest_total"]
    lt = key_rooms["lowest_total"]
    hu = key_rooms["highest_upo"]
    lu = key_rooms["lowest_upo"]
    top_avg_blk = block_summary.iloc[0]
    top_tot_blk = block_summary.sort_values("Total_Units", ascending=False).iloc[0]
    top_upo_blk = block_summary.sort_values("Overall_Units_Per_Occupant", ascending=False).iloc[0]

    right_metrics = [
        ("Highest Total Usage Room", f"{ht['Room_ID']} (Block {ht['Block']}) — {int(ht['Units_Used'])} units"),
        ("Lowest Total Usage Room", f"{lt['Room_ID']} (Block {lt['Block']}) — {int(lt['Units_Used'])} units"),
        ("Highest Units / Occupant Room", f"{hu['Room_ID']} (Block {hu['Block']}) — {hu['Units_Per_Occupant']:.2f} units/occ"),
        ("Lowest Units / Occupant Room", f"{lu['Room_ID']} (Block {lu['Block']}) — {lu['Units_Per_Occupant']:.2f} units/occ"),
        ("Block w/ Highest Total Units", f"Block {top_tot_blk['Block']} ({int(top_tot_blk['Total_Units']):,} units, {int(top_tot_blk['Total_Rooms'])} rooms)"),
        ("Block w/ Highest Avg Units/Room", f"Block {top_avg_blk['Block']} ({top_avg_blk['Avg_Units_Per_Room']:.2f} units/room)"),
        ("Block w/ Highest Units/Occupant", f"Block {top_upo_blk['Block']} ({top_upo_blk['Overall_Units_Per_Occupant']:.2f} units/occ)"),
        ("High-Usage Rooms (400+ units)", int(cat_counts.loc[cat_counts["Usage_Category"] == "High", "Room_Count"].iloc[0])),
        ("Medium-Usage Rooms (200–399)", int(cat_counts.loc[cat_counts["Usage_Category"] == "Medium", "Room_Count"].iloc[0])),
        ("Low-Usage Rooms (<200 units)", int(cat_counts.loc[cat_counts["Usage_Category"] == "Low", "Room_Count"].iloc[0])),
    ]

    for i in range(len(left_metrics)):
        r = 5 + i
        lk, lv = left_metrics[i]
        rk, rv = right_metrics[i]
        ws1.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        ws1.cell(r, 1, lk).font = Font(name="Calibri", size=10, bold=True, color="1E293B")
        ws1.cell(r, 3, lv).font = Font(name="Calibri", size=10, color="1B365D", bold=True)
        ws1.cell(r, 3).alignment = Alignment(horizontal="right", vertical="center")

        ws1.merge_cells(start_row=r, start_column=4, end_row=r, end_column=5)
        ws1.cell(r, 4, rk).font = Font(name="Calibri", size=10, bold=True, color="1E293B")
        ws1.cell(r, 6, rv).font = Font(name="Calibri", size=10, color="006666", bold=True)
        ws1.cell(r, 6).alignment = Alignment(horizontal="left", vertical="center")

        fill_use = zebra_fill if i % 2 == 1 else PatternFill("solid", fgColor="FFFFFF")
        for c in range(1, 7):
            cell = ws1.cell(r, c)
            cell.fill = fill_use
            cell.border = border
        ws1.row_dimensions[r].height = 20

    ws1.merge_cells("A16:F16")
    ws1["A16"] = "Project Submission Note"
    ws1["A16"].font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    ws1["A16"].fill = PatternFill("solid", fgColor="008080")
    ws1.row_dimensions[16].height = 22

    ws1.merge_cells("A17:F19")
    ws1["A17"] = (
        "This workbook contains live Excel formulas in the 'Room Analysis' and 'Block Comparison' tabs. "
        f"Estimated bills use an illustrative hostel flat tariff of Rs. {TARIFF_RATE}/unit. "
        f"Repository: {REPO_URL}"
    )
    ws1["A17"].alignment = Alignment(wrap_text=True, vertical="center", horizontal="left")
    ws1["A17"].font = Font(name="Calibri", size=10, color="334155")
    ws1["A17"].fill = kpi_fill
    for r in range(17, 20):
        for c in range(1, 7):
            ws1.cell(r, c).border = border

    ws1.column_dimensions["A"].width = 20
    ws1.column_dimensions["B"].width = 16
    ws1.column_dimensions["C"].width = 16
    ws1.column_dimensions["D"].width = 20
    ws1.column_dimensions["E"].width = 14
    ws1.column_dimensions["F"].width = 34

    # Sheet 2: Room Analysis (with Excel formulas!)
    ws2 = wb.create_sheet("Room Analysis")
    headers = [
        "Room_ID", "Block", "Units_Used", "Occupants",
        "Units_Per_Occupant", "Estimated_Bill_INR", "Usage_Category"
    ]
    ws2.append(headers)
    for c_idx in range(1, len(headers) + 1):
        cell = ws2.cell(1, c_idx)
        cell.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        cell.fill = hdr_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border
    ws2.row_dimensions[1].height = 25

    for idx, row in final_df.iterrows():
        r = idx + 2
        ws2.cell(r, 1, row["Room_ID"])
        ws2.cell(r, 2, row["Block"])
        ws2.cell(r, 3, int(row["Units_Used"]))
        ws2.cell(r, 4, int(row["Occupants"]))
        ws2.cell(r, 5, f"=ROUND(C{r}/D{r},2)")
        ws2.cell(r, 6, f"=C{r}*{TARIFF_RATE}")
        ws2.cell(r, 7, f'=IF(C{r}>=400,"High",IF(C{r}>=200,"Medium","Low"))')

        cat = row["Usage_Category"]
        base_fill = zebra_fill if idx % 2 == 1 else PatternFill("solid", fgColor="FFFFFF")
        for c_idx in range(1, 8):
            cell = ws2.cell(r, c_idx)
            cell.border = border
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.fill = base_fill
            cell.font = Font(name="Calibri", size=10, color="1E293B")
        ws2.cell(r, 5).number_format = "0.00"
        ws2.cell(r, 6).number_format = '#,##0'
        cat_cell = ws2.cell(r, 7)
        if cat == "High":
            cat_cell.fill = high_fill
            cat_cell.font = Font(name="Calibri", size=10, bold=True, color="991B1B")
        elif cat == "Medium":
            cat_cell.fill = med_fill
            cat_cell.font = Font(name="Calibri", size=10, bold=True, color="92400E")
        else:
            cat_cell.fill = low_fill
            cat_cell.font = Font(name="Calibri", size=10, bold=True, color="166534")

    # Totals row
    tr = len(final_df) + 2
    ws2.cell(tr, 1, "TOTAL / AVG")
    ws2.cell(tr, 2, "All")
    ws2.cell(tr, 3, f"=SUM(C2:C{tr-1})")
    ws2.cell(tr, 4, f"=SUM(D2:D{tr-1})")
    ws2.cell(tr, 5, f"=ROUND(C{tr}/D{tr},2)")
    ws2.cell(tr, 6, f"=SUM(F2:F{tr-1})")
    ws2.cell(tr, 7, f"=COUNTA(A2:A{tr-1})&\" rooms\"")
    for c_idx in range(1, 8):
        cell = ws2.cell(tr, c_idx)
        cell.font = Font(name="Calibri", size=10, bold=True, color="1B365D")
        cell.fill = sub_fill
        cell.border = Border(left=thin_side, right=thin_side, top=med_navy, bottom=med_navy)
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws2.cell(tr, 5).number_format = "0.00"
    ws2.cell(tr, 6).number_format = '#,##0'

    widths_2 = [13, 10, 14, 12, 20, 20, 16]
    for i, w in enumerate(widths_2, start=1):
        ws2.column_dimensions[get_column_letter(i)].width = w
    ws2.freeze_panes = "A2"

    # Sheet 3: Block Comparison (with Excel formulas + chart!)
    ws3 = wb.create_sheet("Block Comparison")
    b_headers = [
        "Block", "Total_Rooms", "Total_Occupants", "Total_Units",
        "Avg_Units_Per_Room", "Max_Room_Units", "Min_Room_Units",
        "Overall_Units_Per_Occupant", "Total_Estimated_Bill_INR"
    ]
    ws3.append(b_headers)
    for c_idx in range(1, len(b_headers) + 1):
        cell = ws3.cell(1, c_idx)
        cell.font = Font(name="Calibri", size=10.5, bold=True, color="FFFFFF")
        cell.fill = hdr_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border
    ws3.row_dimensions[1].height = 30

    last_r = len(final_df) + 1
    for i, b in enumerate(["A", "B", "C"]):
        r = i + 2
        ws3.cell(r, 1, b)
        ws3.cell(r, 2, f'=COUNTIF(\'Room Analysis\'!$B$2:$B${last_r},A{r})')
        ws3.cell(r, 3, f'=SUMIF(\'Room Analysis\'!$B$2:$B${last_r},A{r},\'Room Analysis\'!$D$2:$D${last_r})')
        ws3.cell(r, 4, f'=SUMIF(\'Room Analysis\'!$B$2:$B${last_r},A{r},\'Room Analysis\'!$C$2:$C${last_r})')
        ws3.cell(r, 5, f'=ROUND(D{r}/B{r},2)')
        ws3.cell(r, 6, f'=MAXIFS(\'Room Analysis\'!$C$2:$C${last_r},\'Room Analysis\'!$B$2:$B${last_r},A{r})')
        ws3.cell(r, 7, f'=MINIFS(\'Room Analysis\'!$C$2:$C${last_r},\'Room Analysis\'!$B$2:$B${last_r},A{r})')
        ws3.cell(r, 8, f'=ROUND(D{r}/C{r},2)')
        ws3.cell(r, 9, f'=D{r}*{TARIFF_RATE}')
        fill_use = zebra_fill if i % 2 == 1 else PatternFill("solid", fgColor="FFFFFF")
        for c_idx in range(1, 10):
            cell = ws3.cell(r, c_idx)
            cell.border = border
            cell.fill = fill_use
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.font = Font(name="Calibri", size=10, bold=(c_idx == 1), color="1E293B")
        ws3.cell(r, 5).number_format = "0.00"
        ws3.cell(r, 8).number_format = "0.00"
        ws3.cell(r, 9).number_format = '#,##0'
        ws3.row_dimensions[r].height = 22

    # Note about Excel MAXIFS fallback: openpyxl writes the formula; let's also add a static backup table below for viewers without MAXIFS
    ws3.cell(6, 1, "Static Verified Values (Pandas Output)").font = Font(name="Calibri", size=10.5, bold=True, color="1B365D")
    ws3.append([])
    for c_idx, col_name in enumerate(block_summary.columns, start=1):
        cell = ws3.cell(7, c_idx, col_name)
        cell.font = Font(name="Calibri", size=9.5, bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="008080")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border
    ws3.row_dimensions[7].height = 28
    for i, row in block_summary.iterrows():
        r = 8 + i
        for c_idx, col_name in enumerate(block_summary.columns, start=1):
            val = row[col_name]
            cell = ws3.cell(r, c_idx, val)
            cell.border = border
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.font = Font(name="Calibri", size=9.5)
            cell.fill = zebra_fill if i % 2 == 1 else PatternFill("solid", fgColor="FFFFFF")

    widths_3 = [10, 12, 15, 13, 18, 15, 15, 22, 20, 22]
    for i, w in enumerate(widths_3, start=1):
        ws3.column_dimensions[get_column_letter(i)].width = w

    # Add native Excel bar chart for Block Avg Units & Overall Units/Occ
    chart = BarChart()
    chart.type = "col"
    chart.title = "Total Units Used by Block"
    chart.y_axis.title = "Units"
    chart.x_axis.title = "Block"
    data_ref = Reference(ws3, min_col=4, min_row=1, max_row=4)
    cats_ref = Reference(ws3, min_col=1, min_row=2, max_row=4)
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats_ref)
    chart.legend = None
    chart.width = 16
    chart.height = 9
    chart.series[0].graphicalProperties.solidFill = "1B365D"
    ws3.add_chart(chart, "A13")

    chart2 = BarChart()
    chart2.type = "col"
    chart2.title = "Average Units per Room by Block"
    chart2.y_axis.title = "Avg Units / Room"
    chart2.x_axis.title = "Block"
    data_ref2 = Reference(ws3, min_col=5, min_row=1, max_row=4)
    chart2.add_data(data_ref2, titles_from_data=True)
    chart2.set_categories(cats_ref)
    chart2.legend = None
    chart2.width = 16
    chart2.height = 9
    chart2.series[0].graphicalProperties.solidFill = "008080"
    ws3.add_chart(chart2, "F13")

    # Sheet 4: Original Dataset
    ws4 = wb.create_sheet("Original Dataset")
    ws4.append(list(raw_df.columns))
    for c_idx in range(1, 5):
        cell = ws4.cell(1, c_idx)
        cell.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        cell.fill = hdr_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border
    for i, row in raw_df.iterrows():
        ws4.append([row["Room_ID"], row["Block"], int(row["Units_Used"]), int(row["Occupants"])])
        for c_idx in range(1, 5):
            cell = ws4.cell(i + 2, c_idx)
            cell.border = border
            cell.alignment = Alignment(horizontal="center", vertical="center")
            if i % 2 == 1:
                cell.fill = zebra_fill
    for i, w in enumerate([14, 10, 14, 12], start=1):
        ws4.column_dimensions[get_column_letter(i)].width = w

    excel_path = OUTPUT_DIR / "Student_16_Hostel_Electricity_Report.xlsx"
    wb.save(excel_path)
    return excel_path


def set_cell_bg(cell, hex_color):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    tcPr.append(shd)


def set_table_borders(table, color="CBD5E1", sz="4"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:right w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideV w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def add_styled_docx_table(doc, headers, rows, header_hex="1B365D", font_size=9):
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(table)

    for c, h in enumerate(headers):
        cell = table.rows[0].cells[c]
        set_cell_bg(cell, header_hex)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(3)
        p.paragraph_format.space_after = Pt(3)
        r = p.add_run(str(h))
        r.bold = True
        r.font.size = Pt(font_size)
        r.font.color.rgb = RGBColor(255, 255, 255)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

    for r_idx, row_vals in enumerate(rows):
        bg = "F2F6FA" if r_idx % 2 == 1 else "FFFFFF"
        for c, val in enumerate(row_vals):
            cell = table.rows[r_idx + 1].cells[c]
            set_cell_bg(cell, bg)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(2)
            r = p.add_run(str(val))
            r.font.size = Pt(font_size)
            r.font.color.rgb = RGBColor(30, 41, 59)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

    return table


def build_docx(final_df, high_df, above_avg_upo_df, block_summary, cat_counts, stats, key_rooms, c1, c2, c3, script_paragraphs):
    doc = Document()
    for section in doc.sections:
        section.top_margin = Inches(0.65)
        section.bottom_margin = Inches(0.65)
        section.left_margin = Inches(0.65)
        section.right_margin = Inches(0.65)

    # Normal style
    normal_style = doc.styles["Normal"]
    normal_style.font.name = "Calibri"
    normal_style.font.size = Pt(10)
    normal_style.font.color.rgb = RGBColor(30, 41, 59)

    def add_heading(text, level=1):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(12 if level == 1 else 8)
        p.paragraph_format.space_after = Pt(4)
        run = p.add_run(text)
        run.bold = True
        run.font.size = Pt(14 if level == 1 else 11.5)
        run.font.color.rgb = RGBColor(0x1B, 0x36, 0x5D) if level == 1 else RGBColor(0x00, 0x80, 0x80)
        return p

    # Title banner table
    banner = doc.add_table(rows=1, cols=1)
    banner.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = banner.rows[0].cells[0]
    set_cell_bg(cell, "1B365D")
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(18)
    p.paragraph_format.space_after = Pt(4)
    r_top = p.add_run("PYTHON, NUMPY & PANDAS PROJECT REPORT")
    r_top.font.size = Pt(9.5)
    r_top.font.bold = True
    r_top.font.color.rgb = RGBColor(147, 197, 253)

    p2 = cell.add_paragraph()
    p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p2.paragraph_format.space_after = Pt(4)
    r_title = p2.add_run(f"{STUDENT_LABEL}: {PROJECT_TITLE}")
    r_title.font.size = Pt(20)
    r_title.font.bold = True
    r_title.font.color.rgb = RGBColor(255, 255, 255)

    p3 = cell.add_paragraph()
    p3.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p3.paragraph_format.space_after = Pt(18)
    r_sub = p3.add_run("Calculate units per occupant; identify highest-use room and compare blocks.")
    r_sub.font.size = Pt(11)
    r_sub.font.italic = True
    r_sub.font.color.rgb = RGBColor(226, 232, 240)

    doc.add_paragraph()
    # Metadata box
    meta_rows = [
        ["Student Name", STUDENT_NAME, "Admission Number", ADMISSION_NO],
        ["Project Assignment", f"{STUDENT_LABEL} — Data Analysis", "Submission Date", REPORT_DATE],
        ["Input Dataset", "Student_16_dataset.csv (30 rows)", "Tools Used", "Python, NumPy, Pandas"],
        ["GitHub Repository", REPO_URL, "Illustrative Tariff", f"Rs. {TARIFF_RATE} / unit"],
    ]
    add_styled_docx_table(doc, ["Field", "Details", "Field", "Details"], meta_rows, header_hex="008080", font_size=9)

    # Executive Summary
    add_heading("1. Executive Summary")
    ht = key_rooms["highest_total"]
    lt = key_rooms["lowest_total"]
    hu = key_rooms["highest_upo"]
    lu = key_rooms["lowest_upo"]
    top_tot_blk = block_summary.sort_values("Total_Units", ascending=False).iloc[0]
    top_avg_blk = block_summary.sort_values("Avg_Units_Per_Room", ascending=False).iloc[0]
    top_upo_blk = block_summary.sort_values("Overall_Units_Per_Occupant", ascending=False).iloc[0]

    doc.add_paragraph(
        f"This report analyses monthly electricity usage across {stats['total_rooms']} hostel rooms "
        f"housing {stats['total_occupants']} occupants across Blocks A, B, and C. Data quality checks confirmed "
        f"{stats['missing_values']} missing values and {stats['duplicate_rows']} duplicate rows. "
        f"Total electricity consumed is {stats['total_units']:,} units (estimated Rs. {stats['total_bill']:,} at Rs. {TARIFF_RATE}/unit), "
        f"averaging {stats['mean_units']} units per room and {stats['weighted_upo']} units per occupant overall."
    )

    kpi_rows = [
        [f"{stats['total_units']:,} units", f"{stats['mean_units']} units", f"{stats['weighted_upo']} units/occ", f"Rs. {stats['total_bill']:,}"],
        [f"{stats['total_rooms']} rooms / {stats['total_occupants']} occ", f"Median: {stats['median_units']}", f"Std Dev: {stats['std_units']}", f"Range: {stats['min_units']}–{stats['max_units']} units"],
    ]
    add_styled_docx_table(
        doc,
        ["Total Consumption", "Average per Room", "Overall per Occupant", "Est. Total Bill"],
        kpi_rows,
        header_hex="1B365D",
        font_size=9.5,
    )

    # 2. Methodology & NumPy Results
    add_heading("2. Methodology & NumPy Calculations")
    doc.add_paragraph(
        "Following the assignment checklist, beginner-level Python, NumPy, and Pandas were used to load "
        "`Student_16_dataset.csv`, inspect its structure (30 rows × 4 columns: Room_ID, Block, Units_Used, Occupants), "
        "verify data cleanliness, convert numeric columns to NumPy arrays, compute new calculated columns, "
        "filter and sort records, solve the block comparison challenge, and export cleaned CSV outputs."
    )
    np_rows = [
        ["Total Units Used", "np.sum(units_array)", f"{stats['total_units']:,} units"],
        ["Average Units per Room", "np.mean(units_array)", f"{stats['mean_units']} units"],
        ["Median Units per Room", "np.median(units_array)", f"{stats['median_units']} units"],
        ["Maximum Room Units", "np.max(units_array)", f"{stats['max_units']} units"],
        ["Minimum Room Units", "np.min(units_array)", f"{stats['min_units']} units"],
        ["Standard Deviation (Units)", "np.std(units_array)", f"{stats['std_units']} units"],
        ["Total Occupants", "np.sum(occupants_array)", f"{stats['total_occupants']} occupants"],
        ["Average Occupants per Room", "np.mean(occupants_array)", f"{stats['mean_occupants']} occupants"],
    ]
    add_styled_docx_table(doc, ["Metric", "NumPy Expression", "Result"], np_rows, header_hex="264B77", font_size=9)

    # 3. Key Findings & Challenge Solution
    add_heading("3. Project Challenge: Units per Occupant, Highest-Use Room & Block Comparison")
    key_rows = [
        ["Highest TOTAL Usage Room", ht["Room_ID"], f"Block {ht['Block']}", int(ht["Units_Used"]), int(ht["Occupants"]), f"{ht['Units_Per_Occupant']:.2f}"],
        ["Lowest TOTAL Usage Room", lt["Room_ID"], f"Block {lt['Block']}", int(lt["Units_Used"]), int(lt["Occupants"]), f"{lt['Units_Per_Occupant']:.2f}"],
        ["Highest UNITS PER OCCUPANT", hu["Room_ID"], f"Block {hu['Block']}", int(hu["Units_Used"]), int(hu["Occupants"]), f"{hu['Units_Per_Occupant']:.2f}"],
        ["Lowest UNITS PER OCCUPANT", lu["Room_ID"], f"Block {lu['Block']}", int(lu["Units_Used"]), int(lu["Occupants"]), f"{lu['Units_Per_Occupant']:.2f}"],
    ]
    add_styled_docx_table(
        doc,
        ["Highlight", "Room", "Block", "Units Used", "Occupants", "Units / Occupant"],
        key_rows,
        header_hex="1B365D",
        font_size=9,
    )
    doc.add_paragraph()
    p_note = doc.add_paragraph()
    r = p_note.add_run("Key insight: ")
    r.bold = True
    p_note.add_run(
        f"Total usage and per-occupant usage highlight different rooms. Room {ht['Room_ID']} (Block {ht['Block']}) "
        f"has the highest total bill ({int(ht['Units_Used'])} units across {int(ht['Occupants'])} occupants), whereas "
        f"Room {hu['Room_ID']} (Block {hu['Block']}) is the most electricity-intensive per student "
        f"({hu['Units_Per_Occupant']:.2f} units used by a single occupant — more than double the room average of {stats['mean_upo']})."
    )

    add_heading("3.1 Block-by-Block Comparison Table", level=2)
    b_rows = []
    for _, row in block_summary.iterrows():
        b_rows.append([
            f"Block {row['Block']}",
            int(row["Total_Rooms"]),
            int(row["Total_Occupants"]),
            f"{int(row['Total_Units']):,}",
            f"{row['Avg_Units_Per_Room']:.2f}",
            int(row["Max_Room_Units"]),
            int(row["Min_Room_Units"]),
            f"{row['Overall_Units_Per_Occupant']:.2f}",
            f"Rs. {int(row['Total_Estimated_Bill_INR']):,}",
        ])
    add_styled_docx_table(
        doc,
        ["Block", "Rooms", "Occupants", "Total Units", "Avg/Room", "Max", "Min", "Overall/Occ", "Est. Bill"],
        b_rows,
        header_hex="008080",
        font_size=8.5,
    )

    p_b = doc.add_paragraph()
    p_b.paragraph_format.space_before = Pt(5)
    p_b.add_run(
        f"Block {top_tot_blk['Block']} records the highest total electricity usage ({int(top_tot_blk['Total_Units']):,} units) "
        f"largely because it has the most rooms ({int(top_tot_blk['Total_Rooms'])} rooms vs 9 in Block B and 8 in Block A). "
        f"When normalised fairly, Block {top_avg_blk['Block']} has the highest average consumption per room "
        f"({top_avg_blk['Avg_Units_Per_Room']:.2f} units/room) and Block {top_upo_blk['Block']} has the highest "
        f"overall usage per occupant ({top_upo_blk['Overall_Units_Per_Occupant']:.2f} units/occupant)."
    )

    doc.add_paragraph().add_run().add_picture(str(c1), width=Inches(6.9))

    doc.add_page_break()

    # 4. Visual Analysis & High-Usage Filtering
    add_heading("4. Filtering Results & Visual Analysis")
    doc.add_paragraph(
        f"Filtering Question 1: Which rooms consume 400 or more units (High usage)? "
        f"There are {len(high_df)} high-usage rooms:"
    )
    hi_rows = [
        [r["Room_ID"], f"Block {r['Block']}", int(r["Units_Used"]), int(r["Occupants"]), f"{r['Units_Per_Occupant']:.2f}", f"Rs. {int(r['Estimated_Bill_INR']):,}"]
        for _, r in high_df.iterrows()
    ]
    add_styled_docx_table(doc, ["Room_ID", "Block", "Units_Used", "Occupants", "Units/Occ", "Est. Bill"], hi_rows, header_hex="C0392B", font_size=8.5)

    doc.add_paragraph()
    doc.add_paragraph().add_run().add_picture(str(c2), width=Inches(6.6))
    doc.add_paragraph().add_run().add_picture(str(c3), width=Inches(6.9))

    doc.add_page_break()

    # 5. Complete Room-Level Table
    add_heading("5. Complete Room-Level Analysis Table (All 30 Rooms)")
    doc.add_paragraph("Sorted by total electricity units used (highest first). Output also saved to Student_16_final_analysis.csv.")
    all_rows = [
        [r["Room_ID"], r["Block"], int(r["Units_Used"]), int(r["Occupants"]), f"{r['Units_Per_Occupant']:.2f}", f"Rs. {int(r['Estimated_Bill_INR']):,}", r["Usage_Category"]]
        for _, r in final_df.iterrows()
    ]
    add_styled_docx_table(
        doc,
        ["Room_ID", "Block", "Units_Used", "Occupants", "Units_Per_Occupant", "Est. Bill (INR)", "Category"],
        all_rows,
        header_hex="1B365D",
        font_size=8,
    )

    doc.add_page_break()

    # 6. Reflections & Recommendations
    add_heading("6. Findings, Reflection & Recommendations")
    reflections = [
        ("Question Answered", "How much electricity is used per room and per occupant across the 30 hostel rooms, which rooms use the most/least, and how do Blocks A, B, and C compare?"),
        ("Most Important Finding", f"Room {ht['Room_ID']} (Block {ht['Block']}) uses the highest total electricity ({int(ht['Units_Used'])} units), while Room {hu['Room_ID']} (Block {hu['Block']}) uses the highest per occupant ({hu['Units_Per_Occupant']:.2f} units). Normalising by room count and occupants reveals Block A is the heaviest user per room and per person."),
        ("NumPy Functions Used", "np.sum(), np.mean(), np.median(), np.max(), np.min(), and np.std() were used on NumPy arrays created via .to_numpy() to summarise totals, averages, extremes, and spread."),
        ("Most Useful Pandas Operation", "groupby('Block').agg(...) combined counts, totals, averages, and min/max values for each block in one clean table. Boolean filtering and sort_values() quickly isolated high-usage rooms."),
        ("Future Improvements", "Collect monthly/seasonal data, track heavy appliances (ACs, heaters, refrigerators), apply real slab-based electricity tariffs, and flag rooms exceeding 200 units per occupant for energy audits."),
    ]
    for title, text in reflections:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(4)
        p.paragraph_format.space_after = Pt(3)
        r = p.add_run(f"{title}: ")
        r.bold = True
        r.font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)
        p.add_run(text)

    # 7. 3-5 Minute Presentation Script
    add_heading("7. 3–5 Minute Explanation Script (Approach & Findings)")
    for heading, body in script_paragraphs:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(5)
        p.paragraph_format.space_after = Pt(2)
        rh = p.add_run(f"{heading}: ")
        rh.bold = True
        rh.font.color.rgb = RGBColor(0x00, 0x80, 0x80)
        p.add_run(body)

    docx_path = OUTPUT_DIR / "Student_16_Hostel_Electricity_Report.docx"
    doc.save(docx_path)
    return docx_path


def build_pdf(final_df, high_df, block_summary, cat_counts, stats, key_rooms, c1, c2, c3, script_paragraphs):
    pdf_path = OUTPUT_DIR / "Student_16_Hostel_Electricity_Report.pdf"

    def header_footer(canvas, doc):
        canvas.saveState()
        width, height = A4
        if doc.page > 1:
            canvas.setStrokeColor(colors.HexColor("#CBD5E1"))
            canvas.setLineWidth(0.5)
            canvas.line(0.55 * inch, height - 0.45 * inch, width - 0.55 * inch, height - 0.45 * inch)
            canvas.setFont("Helvetica-Bold", 8)
            canvas.setFillColor(colors.HexColor(NAVY))
            canvas.drawString(0.55 * inch, height - 0.38 * inch, f"{STUDENT_LABEL}: {PROJECT_TITLE}")
            canvas.setFont("Helvetica", 8)
            canvas.setFillColor(colors.HexColor(TEXT_MUTED))
            canvas.drawRightString(width - 0.55 * inch, height - 0.38 * inch, f"{STUDENT_NAME}  |  {ADMISSION_NO}")
        # Footer on every page
        canvas.setStrokeColor(colors.HexColor("#CBD5E1"))
        canvas.setLineWidth(0.5)
        canvas.line(0.55 * inch, 0.48 * inch, width - 0.55 * inch, 0.48 * inch)
        canvas.setFont("Helvetica", 8)
        canvas.setFillColor(colors.HexColor(TEXT_MUTED))
        canvas.drawString(0.55 * inch, 0.33 * inch, f"Hostel Electricity Usage Report  •  {REPORT_DATE}")
        canvas.drawRightString(width - 0.55 * inch, 0.33 * inch, f"Page {doc.page}")
        canvas.restoreState()

    doc = SimpleDocTemplate(
        str(pdf_path),
        pagesize=A4,
        leftMargin=0.50 * inch,
        rightMargin=0.50 * inch,
        topMargin=0.55 * inch,
        bottomMargin=0.55 * inch,
        title=f"{STUDENT_LABEL} - {PROJECT_TITLE}",
        author=STUDENT_NAME,
    )

    styles = getSampleStyleSheet()
    s_h1 = ParagraphStyle("H1Custom", parent=styles["Heading1"], fontName="Helvetica-Bold",
                          fontSize=11.8, textColor=colors.HexColor(NAVY), spaceBefore=8, spaceAfter=3)
    s_h2 = ParagraphStyle("H2Custom", parent=styles["Heading2"], fontName="Helvetica-Bold",
                          fontSize=10, textColor=colors.HexColor(TEAL), spaceBefore=6, spaceAfter=3)
    s_body = ParagraphStyle("BodyCustom", parent=styles["BodyText"], fontName="Helvetica",
                            fontSize=8.4, leading=11.6, textColor=colors.HexColor(TEXT_DARK), spaceAfter=3)
    s_small = ParagraphStyle("SmallCustom", parent=styles["BodyText"], fontName="Helvetica",
                             fontSize=7.8, leading=10.5, textColor=colors.HexColor(TEXT_MUTED), spaceAfter=3)

    def make_table(data, col_widths, hdr_color=NAVY, font_size=7.8, pad=3.2):
        t = Table(data, colWidths=col_widths, repeatRows=1)
        t.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor(hdr_color)),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
            ("FONTSIZE", (0, 0), (-1, 0), font_size),
            ("ALIGN", (0, 0), (-1, -1), "CENTER"),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("FONTNAME", (0, 1), (-1, -1), "Helvetica"),
            ("FONTSIZE", (0, 1), (-1, -1), font_size - 0.2),
            ("TEXTCOLOR", (0, 1), (-1, -1), colors.HexColor(TEXT_DARK)),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor(LIGHT_BG)]),
            ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor(BORDER_HEX)),
            ("TOPPADDING", (0, 0), (-1, -1), pad),
            ("BOTTOMPADDING", (0, 0), (-1, -1), pad),
        ]))
        return t

    story = []
    avail_w = A4[0] - 1.0 * inch

    # Cover Banner
    banner_data = [[
        Paragraph(
            f"<font size='8' color='#93C5FD'><b>PYTHON, NUMPY &amp; PANDAS PROJECT REPORT</b></font><br/>"
            f"<font size='18' color='white'><b>{STUDENT_LABEL}: {PROJECT_TITLE}</b></font><br/>"
            f"<font size='9.5' color='#E2E8F0'><i>Calculate units per occupant; identify highest-use room and compare blocks.</i></font>",
            ParagraphStyle("Banner", alignment=TA_CENTER, leading=16),
        )
    ]]
    banner = Table(banner_data, colWidths=[avail_w])
    banner.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor(NAVY)),
        ("TOPPADDING", (0, 0), (-1, -1), 13),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 13),
        ("LEFTPADDING", (0, 0), (-1, -1), 14),
        ("RIGHTPADDING", (0, 0), (-1, -1), 14),
    ]))
    story.append(banner)
    story.append(Spacer(1, 6))

    # Student Metadata (GitHub URL cleanly spans across 3 columns so zero overflow!)
    meta_data = [
        ["Student Name", STUDENT_NAME, "Admission Number", ADMISSION_NO],
        ["Assignment", f"{STUDENT_LABEL} — Data Analysis", "Submission Date", REPORT_DATE],
        ["Dataset", "Student_16_dataset.csv (30 rows)", "Tools Used", "Python, NumPy, Pandas"],
        ["GitHub Repo", REPO_URL, "", ""],
    ]
    meta_tbl = Table(meta_data, colWidths=[avail_w * 0.18, avail_w * 0.34, avail_w * 0.21, avail_w * 0.27])
    meta_tbl.setStyle(TableStyle([
        ("SPAN", (1, 3), (3, 3)),
        ("BACKGROUND", (0, 0), (0, -1), colors.HexColor("#E6EEF5")),
        ("BACKGROUND", (2, 0), (2, 2), colors.HexColor("#E6EEF5")),
        ("FONTNAME", (0, 0), (0, -1), "Helvetica-Bold"),
        ("FONTNAME", (2, 0), (2, 2), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, -1), 7.9),
        ("TEXTCOLOR", (0, 0), (-1, -1), colors.HexColor(TEXT_DARK)),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor(BORDER_HEX)),
        ("TOPPADDING", (0, 0), (-1, -1), 3.6),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 3.6),
        ("LEFTPADDING", (0, 0), (-1, -1), 6),
    ]))
    story.append(meta_tbl)
    story.append(Spacer(1, 6))

    # KPI Cards
    kpi_data = [[
        Paragraph(f"<font size='7.3' color='#475569'><b>TOTAL UNITS USED</b></font><br/><font size='13.5' color='{NAVY}'><b>{stats['total_units']:,}</b></font><br/><font size='6.8' color='#64748B'>{stats['total_rooms']} rooms • {stats['total_occupants']} occupants</font>", ParagraphStyle("k1", alignment=TA_CENTER, leading=12.5)),
        Paragraph(f"<font size='7.3' color='#475569'><b>AVG UNITS / ROOM</b></font><br/><font size='13.5' color='{TEAL}'><b>{stats['mean_units']}</b></font><br/><font size='6.8' color='#64748B'>Median: {stats['median_units']} • Std: {stats['std_units']}</font>", ParagraphStyle("k2", alignment=TA_CENTER, leading=12.5)),
        Paragraph(f"<font size='7.3' color='#475569'><b>OVERALL UNITS / OCC</b></font><br/><font size='13.5' color='{AMBER}'><b>{stats['weighted_upo']}</b></font><br/><font size='6.8' color='#64748B'>Room avg: {stats['mean_upo']} units/occ</font>", ParagraphStyle("k3", alignment=TA_CENTER, leading=12.5)),
        Paragraph(f"<font size='7.3' color='#475569'><b>EST. TOTAL BILL</b></font><br/><font size='13.5' color='{GREEN}'><b>Rs. {stats['total_bill']:,}</b></font><br/><font size='6.8' color='#64748B'>@ Rs. {TARIFF_RATE}/unit flat tariff</font>", ParagraphStyle("k4", alignment=TA_CENTER, leading=12.5)),
    ]]
    kpi_tbl = Table(kpi_data, colWidths=[avail_w / 4] * 4)
    kpi_tbl.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#F8FAFC")),
        ("BOX", (0, 0), (0, 0), 1, colors.HexColor(NAVY)),
        ("BOX", (1, 0), (1, 0), 1, colors.HexColor(TEAL)),
        ("BOX", (2, 0), (2, 0), 1, colors.HexColor(AMBER)),
        ("BOX", (3, 0), (3, 0), 1, colors.HexColor(GREEN)),
        ("TOPPADDING", (0, 0), (-1, -1), 5.5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 5.5),
    ]))
    story.append(kpi_tbl)

    story.append(Paragraph("1. Executive Summary & Data Quality", s_h1))
    ht = key_rooms["highest_total"]
    lt = key_rooms["lowest_total"]
    hu = key_rooms["highest_upo"]
    lu = key_rooms["lowest_upo"]
    top_tot_blk = block_summary.sort_values("Total_Units", ascending=False).iloc[0]
    top_avg_blk = block_summary.sort_values("Avg_Units_Per_Room", ascending=False).iloc[0]
    top_upo_blk = block_summary.sort_values("Overall_Units_Per_Occupant", ascending=False).iloc[0]

    story.append(Paragraph(
        f"This project analyses electricity consumption across <b>{stats['total_rooms']} hostel rooms</b> "
        f"in Blocks A, B, and C using beginner-level Python, NumPy, and Pandas. The original CSV dataset "
        f"(<b>Student_16_dataset.csv</b>) contains 4 columns (Room_ID, Block, Units_Used, Occupants) with "
        f"<b>{stats['missing_values']} missing values</b> and <b>{stats['duplicate_rows']} duplicate rows</b>. "
        f"All three calculated metrics (<i>Units_Per_Occupant</i>, <i>Estimated_Bill_INR</i>, and <i>Usage_Category</i>) "
        f"were added to evaluate efficiency fairly across different room sizes.",
        s_body
    ))

    story.append(Paragraph("2. NumPy Statistical Calculations", s_h1))
    np_data = [
        ["Metric", "NumPy Function Used", "Result"],
        ["Total Units Used", "np.sum(units_array)", f"{stats['total_units']:,} units"],
        ["Average Units per Room", "np.mean(units_array)", f"{stats['mean_units']} units"],
        ["Median Units per Room", "np.median(units_array)", f"{stats['median_units']} units"],
        ["Maximum / Minimum Units", "np.max() / np.min()", f"{stats['max_units']} / {stats['min_units']} units"],
        ["Standard Deviation", "np.std(units_array)", f"{stats['std_units']} units"],
        ["Total / Average Occupants", "np.sum() / np.mean()", f"{stats['total_occupants']} total / {stats['mean_occupants']} avg"],
    ]
    story.append(make_table(np_data, [avail_w * 0.36, avail_w * 0.34, avail_w * 0.30], hdr_color=STEEL, font_size=8.3))

    story.append(Paragraph("3. Project Challenge: Key Rooms & Block Comparison", s_h1))
    key_data = [
        ["Highlight", "Room", "Block", "Units Used", "Occupants", "Units / Occupant"],
        ["Highest TOTAL Usage", ht["Room_ID"], f"Block {ht['Block']}", str(int(ht["Units_Used"])), str(int(ht["Occupants"])), f"{ht['Units_Per_Occupant']:.2f}"],
        ["Lowest TOTAL Usage", lt["Room_ID"], f"Block {lt['Block']}", str(int(lt["Units_Used"])), str(int(lt["Occupants"])), f"{lt['Units_Per_Occupant']:.2f}"],
        ["Highest UNITS / OCCUPANT", hu["Room_ID"], f"Block {hu['Block']}", str(int(hu["Units_Used"])), str(int(hu["Occupants"])), f"{hu['Units_Per_Occupant']:.2f}"],
        ["Lowest UNITS / OCCUPANT", lu["Room_ID"], f"Block {lu['Block']}", str(int(lu["Units_Used"])), str(int(lu["Occupants"])), f"{lu['Units_Per_Occupant']:.2f}"],
    ]
    story.append(make_table(key_data, [avail_w * 0.30, avail_w * 0.11, avail_w * 0.12, avail_w * 0.15, avail_w * 0.14, avail_w * 0.18], hdr_color=NAVY, font_size=8.3))
    story.append(Spacer(1, 5))
    story.append(Paragraph(
        f"<b>Why both metrics matter:</b> Room <b>{ht['Room_ID']} (Block {ht['Block']})</b> has the highest <i>total</i> consumption "
        f"({int(ht['Units_Used'])} units, shared by {int(ht['Occupants'])} students), while Room <b>{hu['Room_ID']} (Block {hu['Block']})</b> "
        f"has the highest <i>per-occupant</i> consumption (<b>{hu['Units_Per_Occupant']:.2f} units</b> used by just 1 student).",
        s_body
    ))

    story.append(Paragraph("Block-by-Block Comparison Summary", s_h2))
    b_data = [["Block", "Rooms", "Occ.", "Total Units", "Avg/Room", "Max", "Min", "Overall/Occ", "Est. Bill (Rs.)"]]
    for _, row in block_summary.iterrows():
        b_data.append([
            f"Block {row['Block']}",
            str(int(row["Total_Rooms"])),
            str(int(row["Total_Occupants"])),
            f"{int(row['Total_Units']):,}",
            f"{row['Avg_Units_Per_Room']:.2f}",
            str(int(row["Max_Room_Units"])),
            str(int(row["Min_Room_Units"])),
            f"{row['Overall_Units_Per_Occupant']:.2f}",
            f"{int(row['Total_Estimated_Bill_INR']):,}",
        ])
    story.append(make_table(
        b_data,
        [avail_w * 0.11, avail_w * 0.08, avail_w * 0.07, avail_w * 0.13, avail_w * 0.12,
         avail_w * 0.08, avail_w * 0.08, avail_w * 0.14, avail_w * 0.19],
        hdr_color=TEAL,
        font_size=8.0,
    ))
    story.append(Spacer(1, 5))
    story.append(Paragraph(
        f"Block {top_tot_blk['Block']} consumes the most electricity overall ({int(top_tot_blk['Total_Units']):,} units) "
        f"primarily because it has {int(top_tot_blk['Total_Rooms'])} rooms. On a fair per-room and per-occupant basis, "
        f"<b>Block {top_avg_blk['Block']}</b> leads average units per room ({top_avg_blk['Avg_Units_Per_Room']:.2f}) and "
        f"<b>Block {top_upo_blk['Block']}</b> leads overall units per occupant ({top_upo_blk['Overall_Units_Per_Occupant']:.2f}).",
        s_body
    ))

    # Page 2: Visual Charts + High-Usage Rooms
    story.append(PageBreak())
    story.append(Paragraph("4. Visual Charts & Block Insights", s_h1))
    story.append(RLImage(str(c1), width=avail_w, height=avail_w * 0.345))
    story.append(Spacer(1, 10))
    story.append(RLImage(str(c2), width=avail_w * 0.96, height=avail_w * 0.445))
    story.append(Spacer(1, 10))
    story.append(RLImage(str(c3), width=avail_w, height=avail_w * 0.375))

    # Page 3: High-usage filter + Complete 30-room table
    story.append(PageBreak())
    story.append(Paragraph(f"5. Filtered High-Usage Rooms (400+ Units — {len(high_df)} Rooms)", s_h1))
    hi_data = [["Room_ID", "Block", "Units_Used", "Occupants", "Units_Per_Occupant", "Est. Bill (Rs.)"]]
    for _, r in high_df.iterrows():
        hi_data.append([
            r["Room_ID"], f"Block {r['Block']}", str(int(r["Units_Used"])),
            str(int(r["Occupants"])), f"{r['Units_Per_Occupant']:.2f}", f"{int(r['Estimated_Bill_INR']):,}"
        ])
    story.append(make_table(hi_data, [avail_w * 0.14, avail_w * 0.13, avail_w * 0.16, avail_w * 0.15, avail_w * 0.22, avail_w * 0.20], hdr_color=CORAL, font_size=7.4, pad=1.8))

    story.append(Paragraph("6. Complete Room-Level Analysis (All 30 Rooms, Sorted by Units Used)", s_h1))
    all_data = [["Room_ID", "Block", "Units_Used", "Occupants", "Units / Occupant", "Est. Bill (Rs.)", "Category"]]
    for _, r in final_df.iterrows():
        all_data.append([
            r["Room_ID"], r["Block"], str(int(r["Units_Used"])), str(int(r["Occupants"])),
            f"{r['Units_Per_Occupant']:.2f}", f"{int(r['Estimated_Bill_INR']):,}", r["Usage_Category"]
        ])
    t_all = Table(all_data, colWidths=[avail_w * 0.12, avail_w * 0.09, avail_w * 0.14, avail_w * 0.12, avail_w * 0.19, avail_w * 0.19, avail_w * 0.15], repeatRows=1)
    t_all.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor(NAVY)),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, 0), 7.2),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("FONTNAME", (0, 1), (-1, -1), "Helvetica"),
        ("FONTSIZE", (0, 1), (-1, -1), 6.8),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor(LIGHT_BG)]),
        ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor(BORDER_HEX)),
        ("TOPPADDING", (0, 0), (-1, -1), 1.5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 1.5),
    ]))
    story.append(t_all)

    # Page 4: Reflection + 3-5 Min Explanation Script
    story.append(PageBreak())
    story.append(Paragraph("7. Findings, Reflection & Recommendations", s_h1))
    reflections = [
        ("1. What question did this analysis answer?", "How electricity usage varies across 30 hostel rooms and 3 blocks (A, B, and C), both in total terms and per occupant, and which rooms/blocks need attention first."),
        ("2. Key Finding", f"Room {ht['Room_ID']} (Block {ht['Block']}) uses the highest total electricity ({int(ht['Units_Used'])} units), while Room {hu['Room_ID']} (Block {hu['Block']}) uses the highest per occupant ({hu['Units_Per_Occupant']:.2f} units). Although Block {top_tot_blk['Block']} has the highest total consumption, Block {top_avg_blk['Block']} has the highest average consumption per room and Block {top_upo_blk['Block']} has the highest usage per occupant."),
        ("3. NumPy Functions Used", "np.sum(), np.mean(), np.median(), np.max(), np.min(), and np.std() were applied to NumPy arrays converted via .to_numpy()."),
        ("4. Most Useful Pandas Operation", "groupby('Block').agg(...) consolidated room counts, occupants, total/average units, and min/max values for fair block comparison. Boolean filtering and sort_values() quickly isolated high-usage rooms."),
        ("5. Future Improvements", "Track monthly/seasonal usage, inspect high-power appliances (AC, heater, fridge), use real slab-based electricity tariffs, and set automated alerts above 200 units per occupant."),
    ]
    for title, text in reflections:
        story.append(Paragraph(f"<b>{title}</b><br/>{text}", s_body))
        story.append(Spacer(1, 2))

    story.append(Spacer(1, 6))
    story.append(Paragraph("8. 3–5 Minute Presentation / Explanation Script", s_h1))
    story.append(Paragraph(
        "<i>Use this structured script during your viva or 3–5 minute video/audio walkthrough.</i>",
        s_small
    ))
    for heading, body in script_paragraphs:
        story.append(Paragraph(f"<b><font color='{TEAL}'>{heading}</font></b><br/>{body}", s_body))
        story.append(Spacer(1, 2))

    story.append(Spacer(1, 8))
    story.append(HRFlowable(width="100%", thickness=0.6, color=colors.HexColor(BORDER_HEX)))
    story.append(Paragraph(
        f"Submitted by <b>{STUDENT_NAME}</b> (Admission No: <b>{ADMISSION_NO}</b>)  •  GitHub: {REPO_URL}",
        ParagraphStyle("FooterNote", alignment=TA_CENTER, fontSize=8, textColor=colors.HexColor(TEXT_MUTED), spaceBefore=6),
    ))

    doc.build(story, onFirstPage=header_footer, onLaterPages=header_footer)
    return pdf_path


def make_explanation_script(stats, key_rooms, block_summary, high_df):
    ht = key_rooms["highest_total"]
    lt = key_rooms["lowest_total"]
    hu = key_rooms["highest_upo"]
    lu = key_rooms["lowest_upo"]
    top_tot_blk = block_summary.sort_values("Total_Units", ascending=False).iloc[0]
    top_avg_blk = block_summary.sort_values("Avg_Units_Per_Room", ascending=False).iloc[0]
    top_upo_blk = block_summary.sort_values("Overall_Units_Per_Occupant", ascending=False).iloc[0]
    low_avg_blk = block_summary.sort_values("Avg_Units_Per_Room", ascending=True).iloc[0]

    return [
        ("0:00 – 0:40 | Introduction",
         f"Hello everyone! My name is {STUDENT_NAME}, admission number {ADMISSION_NO}. "
         f"My project is Student 16 — Hostel Electricity Usage Analyzer. I used Python, NumPy, and Pandas "
         f"to explore electricity readings from {stats['total_rooms']} hostel rooms across Blocks A, B, and C, "
         f"calculate units per occupant, identify the highest-use room, and compare the three blocks."),
        ("0:40 – 1:30 | Dataset & Cleaning Checks",
         f"I loaded Student_16_dataset.csv into a Pandas DataFrame and inspected its first five rows, shape "
         f"({stats['total_rooms']} rows and {stats['total_cols']} columns: Room_ID, Block, Units_Used, and Occupants), "
         f"and data types. Using isnull().sum() and duplicated().sum(), I confirmed there are {stats['missing_values']} "
         f"missing values and {stats['duplicate_rows']} duplicate rows — so the dataset is clean and ready for analysis."),
        ("1:30 – 2:20 | NumPy Statistics & Calculated Columns",
         f"Next, I converted Units_Used and Occupants into NumPy arrays using .to_numpy(). With NumPy functions, "
         f"I found a total of {stats['total_units']:,} units used across {stats['total_occupants']} occupants, "
         f"with an average of {stats['mean_units']} units per room, a median of {stats['median_units']}, "
         f"a minimum of {stats['min_units']}, a maximum of {stats['max_units']}, and a standard deviation of {stats['std_units']}. "
         f"I then added three new Pandas columns: Units_Per_Occupant, Estimated_Bill_INR (using an illustrative rate of "
         f"Rs. {TARIFF_RATE} per unit), and Usage_Category (Low, Medium, or High)."),
        ("2:20 – 3:30 | Filtering, Sorting & Key Rooms",
         f"By filtering for rooms using 400 or more units, I found {len(high_df)} high-usage rooms. "
         f"Sorting revealed an important distinction: Room {ht['Room_ID']} in Block {ht['Block']} has the highest "
         f"total consumption at {int(ht['Units_Used'])} units (shared by {int(ht['Occupants'])} students), "
         f"while Room {lt['Room_ID']} in Block {lt['Block']} has the lowest total at {int(lt['Units_Used'])} units. "
         f"However, when dividing by occupants for a fair comparison, Room {hu['Room_ID']} in Block {hu['Block']} "
         f"stands out at {hu['Units_Per_Occupant']:.2f} units used by just one student, compared to "
         f"{lu['Room_ID']} in Block {lu['Block']} at only {lu['Units_Per_Occupant']:.2f} units per occupant."),
        ("3:30 – 4:20 | Block Comparison & Conclusion",
         f"Using groupby('Block').agg(), I compared all three blocks. Block {top_tot_blk['Block']} shows the highest "
         f"total usage ({int(top_tot_blk['Total_Units']):,} units) mainly because it has the most rooms ({int(top_tot_blk['Total_Rooms'])} rooms). "
         f"To compare fairly, I checked average units per room and overall units per occupant: Block {top_avg_blk['Block']} "
         f"is highest at {top_avg_blk['Avg_Units_Per_Room']:.2f} units per room and Block {top_upo_blk['Block']} is highest "
         f"at {top_upo_blk['Overall_Units_Per_Occupant']:.2f} units per occupant, whereas Block {low_avg_blk['Block']} "
         f"has the lowest average per room ({low_avg_blk['Avg_Units_Per_Room']:.2f}). "
         f"Finally, I exported the cleaned room analysis and block summary as CSV files, plus Excel, Word, and PDF reports. Thank you!"),
    ]


def write_script_and_readme(stats, key_rooms, block_summary, high_df, script_paragraphs):
    ht = key_rooms["highest_total"]
    lt = key_rooms["lowest_total"]
    hu = key_rooms["highest_upo"]
    lu = key_rooms["lowest_upo"]

    script_md = [
        f"# 3–5 Minute Explanation Script — {STUDENT_LABEL}: {PROJECT_TITLE}",
        "",
        f"**Student Name:** {STUDENT_NAME}  ",
        f"**Admission Number:** {ADMISSION_NO}  ",
        "",
    ]
    for heading, body in script_paragraphs:
        script_md.append(f"## {heading}")
        script_md.append(body)
        script_md.append("")
    (BASE_DIR / "explanation_script.md").write_text("\n".join(script_md), encoding="utf-8")

    # Block summary markdown table
    b_lines = [
        "| Block | Rooms | Occupants | Total Units | Avg Units/Room | Max | Min | Overall Units/Occ | Est. Bill (INR) |",
        "| :--- | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :---: |",
    ]
    for _, r in block_summary.iterrows():
        b_lines.append(
            f"| Block {r['Block']} | {int(r['Total_Rooms'])} | {int(r['Total_Occupants'])} | "
            f"{int(r['Total_Units']):,} | {r['Avg_Units_Per_Room']:.2f} | {int(r['Max_Room_Units'])} | "
            f"{int(r['Min_Room_Units'])} | {r['Overall_Units_Per_Occupant']:.2f} | ₹{int(r['Total_Estimated_Bill_INR']):,} |"
        )

    readme = f"""# {STUDENT_LABEL} — {PROJECT_TITLE}

**Name:** {STUDENT_NAME}  
**Admission Number:** {ADMISSION_NO}  
**Date:** {REPORT_DATE}  

## Project Overview
This project uses beginner-level **Python**, **NumPy**, and **Pandas** to analyse hostel electricity consumption across **{stats['total_rooms']} rooms** and **{stats['total_occupants']} occupants** in Blocks A, B, and C.

**Project Challenge:** Calculate units per occupant; identify the highest-use room and compare blocks.

## Key Highlights
| Metric | Value |
| :--- | :--- |
| Total Electricity Used | **{stats['total_units']:,} units** |
| Average Units per Room (`np.mean`) | **{stats['mean_units']} units** |
| Median Units per Room (`np.median`) | **{stats['median_units']} units** |
| Overall Units per Occupant | **{stats['weighted_upo']} units/occupant** |
| Highest **Total** Usage Room | **{ht['Room_ID']}** (Block {ht['Block']}) — {int(ht['Units_Used'])} units, {int(ht['Occupants'])} occupants |
| Lowest **Total** Usage Room | **{lt['Room_ID']}** (Block {lt['Block']}) — {int(lt['Units_Used'])} units, {int(lt['Occupants'])} occupant |
| Highest **Units per Occupant** | **{hu['Room_ID']}** (Block {hu['Block']}) — {hu['Units_Per_Occupant']:.2f} units/occupant |
| Lowest **Units per Occupant** | **{lu['Room_ID']}** (Block {lu['Block']}) — {lu['Units_Per_Occupant']:.2f} units/occupant |
| High-Usage Rooms (400+ units) | **{len(high_df)} rooms** |
| Estimated Total Bill (@ ₹{TARIFF_RATE}/unit*) | **₹{stats['total_bill']:,}** |

*Note: ₹{TARIFF_RATE}/unit is an illustrative flat hostel tariff used for reporting.*

## Block Comparison Summary
{chr(10).join(b_lines)}

![Block Comparison](charts/block_comparison.png)
![Top 10 Rooms by Units per Occupant](charts/units_per_occupant_top_rooms.png)
![Usage Distribution](charts/usage_distribution.png)

## Repository Files
- `Student_16_dataset.csv` — Original input dataset (30 rooms, 4 columns)
- `Student_16_Hostel_Electricity_Usage_Analyzer.ipynb` — Completed & executed Jupyter notebook (pure beginner-level NumPy & Pandas)
- `explanation_script.md` — 3–5 minute explanation script covering approach & findings
- `output/Student_16_final_analysis.csv` — Final room-level CSV output (sorted by total usage)
- `output/Student_16_block_summary.csv` — Block comparison CSV output
- `output/Student_16_Hostel_Electricity_Report.xlsx` — Formatted Excel workbook with formulas and charts
- `output/Student_16_Hostel_Electricity_Report.pdf` — Formatted PDF report
- `output/Student_16_Hostel_Electricity_Report.docx` — Formatted Word report
- `charts/` — High-resolution PNG charts used in the reports and README
- `build_reports.py` — Script that generates charts, Excel, PDF, DOCX, README, and explanation script

## How to Run Locally
1. Ensure Python 3 and `numpy`, `pandas` are installed:
   ```bash
   pip install numpy pandas
   ```
2. Open and run `Student_16_Hostel_Electricity_Usage_Analyzer.ipynb` in Jupyter Notebook or VS Code.
3. To regenerate the PDF, Word, Excel reports and charts:
   ```bash
   pip install matplotlib openpyxl python-docx reportlab
   python build_reports.py
   ```
"""
    (BASE_DIR / "README.md").write_text(readme, encoding="utf-8")


def main():
    raw_df, df, final_df, high_df, above_avg_upo_df, block_summary, cat_counts, stats, key_rooms = analyze_data()
    # Save CSV outputs from here too as a guarantee (notebook also saves them)
    final_df.to_csv(OUTPUT_DIR / "Student_16_final_analysis.csv", index=False)
    block_summary.to_csv(OUTPUT_DIR / "Student_16_block_summary.csv", index=False)

    c1, c2, c3 = generate_charts(df, block_summary, cat_counts, stats)
    script_paragraphs = make_explanation_script(stats, key_rooms, block_summary, high_df)
    excel_path = build_excel(raw_df, final_df, block_summary, cat_counts, stats, key_rooms)
    docx_path = build_docx(final_df, high_df, above_avg_upo_df, block_summary, cat_counts, stats, key_rooms, c1, c2, c3, script_paragraphs)
    pdf_path = build_pdf(final_df, high_df, block_summary, cat_counts, stats, key_rooms, c1, c2, c3, script_paragraphs)
    write_script_and_readme(stats, key_rooms, block_summary, high_df, script_paragraphs)

    print("ALL REPORTS GENERATED SUCCESSFULLY!")
    print("Stats:", stats)
    print("\nBlock Summary:")
    print(block_summary.to_string(index=False))
    print(f"\nExcel: {excel_path}")
    print(f"DOCX : {docx_path}")
    print(f"PDF  : {pdf_path}")


if __name__ == "__main__":
    main()
