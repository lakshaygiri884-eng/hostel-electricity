# Student 16 — Hostel Electricity Usage Analyzer

**Name:** Lakshay Giri  
**Admission Number:** 2026B15310189  
**Date:** 25 December 2026  

## Project Overview
This project uses beginner-level **Python**, **NumPy**, and **Pandas** to analyse hostel electricity consumption across **30 rooms** and **79 occupants** in Blocks A, B, and C.

**Project Challenge:** Calculate units per occupant; identify the highest-use room and compare blocks.

## Key Highlights
| Metric | Value |
| :--- | :--- |
| Total Electricity Used | **9,107 units** |
| Average Units per Room (`np.mean`) | **303.57 units** |
| Median Units per Room (`np.median`) | **296.0 units** |
| Overall Units per Occupant | **115.28 units/occupant** |
| Highest **Total** Usage Room | **R07** (Block C) — 490 units, 3 occupants |
| Lowest **Total** Usage Room | **R04** (Block B) — 84 units, 1 occupant |
| Highest **Units per Occupant** | **R19** (Block A) — 319.00 units/occupant |
| Lowest **Units per Occupant** | **R23** (Block B) — 29.00 units/occupant |
| High-Usage Rooms (400+ units) | **11 rooms** |
| Estimated Total Bill (@ ₹8/unit*) | **₹72,856** |

*Note: ₹8/unit is an illustrative flat hostel tariff used for reporting.*

## Block Comparison Summary
| Block | Rooms | Occupants | Total Units | Avg Units/Room | Max | Min | Overall Units/Occ | Est. Bill (INR) |
| :--- | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :---: |
| Block A | 8 | 20 | 2,801 | 350.12 | 466 | 182 | 140.05 | ₹22,408 |
| Block B | 9 | 26 | 2,728 | 303.11 | 483 | 84 | 104.92 | ₹21,824 |
| Block C | 13 | 33 | 3,578 | 275.23 | 490 | 129 | 108.42 | ₹28,624 |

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
