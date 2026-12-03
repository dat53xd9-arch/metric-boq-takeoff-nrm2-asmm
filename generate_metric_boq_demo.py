"""Metric Construction Quantity Takeoff & Live-Formula Excel BOQ Generator.

Follows RICS NRM2 (UK) / AIQS ASMM (Australia) / SISV SMM2 (Singapore) audit-trail
measurement conventions, including explicit opening deductions (-1 factor) and an
'Assume & Disclose' RFI Register linked directly to CAD drawing QA findings.

100% synthetic sample project ('Bayside Commercial Pavilion — Level 01', 24m x 15m).
Zero proprietary CAD/BIM software license required.
"""

from __future__ import annotations

import argparse
import math
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


# Synthetic Audit-Trail Takeoff Lines (traced to Bayside Commercial Pavilion Grid A-E / 1-4)
# Fields: (boq_code, trade, dwg_ref, grid_loc, desc, timesing, L, W, H, sign, unit, source_note)
TAKEOFF_LINES = [
    # Trade 01: Concrete Structure
    ("01.01", "01 Concrete Frame", "S-101", "Grids A-E / 1-4", "Reinforced concrete columns 400x400mm, Grade N40 (clear height 3.60m)", 20, 0.40, 0.40, 3.60, 1, "m3", "DXF S-COLS-CONC (20 closed polys)"),
    ("01.02", "01 Concrete Frame", "S-101", "Grids 1-4 (X-Dir)", "RC primary beams 300x550mm along X-grids (clear spans between columns)", 16, 5.60, 0.30, 0.55, 1, "m3", "DXF S-BEAM-CONC X-spans"),
    ("01.02", "01 Concrete Frame", "S-101", "Grids A-E (Y-Dir)", "RC secondary beams 300x500mm along Y-grids (clear spans between columns)", 15, 4.60, 0.30, 0.50, 1, "m3", "DXF S-BEAM-CONC Y-spans"),
    ("01.03", "01 Concrete Frame", "S-102", "Level 01 Full Plate", "Suspended RC floor slab 200mm thick, Grade N32 (gross plate 24.0 x 15.0m)", 1, 24.00, 15.00, 0.20, 1, "m3", "Assumed 200mm slab (see RFI-04)"),
    ("01.04", "01 Concrete Frame", "S-101", "Grids A-E / 1-4", "Formwork to vertical column faces (4 sides x 0.40m perimeter = 1.60m)", 20, 1.60, None, 3.60, 1, "m2", "Derived from 20x 400x400 columns"),
    ("01.05", "01 Concrete Frame", "S-101", "Level 01 Beams", "Formwork to RC beam soffits & sides (avg girth 1.35m)", 1, 158.60, 1.35, None, 1, "m2", "DXF S-BEAM-CONC total 158.60m"),
    ("01.06", "01 Concrete Frame", "S-102", "Level 01 Slab", "Soffit formwork to suspended floor slab (net between beams)", 1, 312.40, None, None, 1, "m2", "Gross 360m2 less 47.6m2 beam soffits"),

    # Trade 02: Walls & Internal Partitions (with explicit Door/Window Deductions!)
    ("02.01", "02 Walls & Partitions", "A-101", "Outer Perimeter", "200mm external insulated precast/blockwork wall (gross perimeter 78.0m x 3.60m)", 1, 78.00, None, 3.60, 1, "m2", "DXF A-WALL-EXT outer loop"),
    ("02.01", "02 Walls & Partitions", "A-101", "South & North Facade", "DEDUCT: External window openings W-S01..W-N04 (1.80m x 1.50m)", 7, 1.80, None, 1.50, -1, "m2", "DXF A-WIND 7x BLK_WIN_1800"),
    ("02.01", "02 Walls & Partitions", "A-101", "South Main Entry", "DEDUCT: Double entry door opening D-01 (1.20m x 2.20m)", 1, 1.20, None, 2.20, -1, "m2", "DXF A-DOOR BLK_DOOR_1200_DBL"),
    ("02.02", "02 Walls & Partitions", "A-101", "Internal Zones", "100mm acoustic stud drywall partition, 13mm plasterboard both sides (deduplicated)", 1, 63.40, None, 3.10, 1, "m2", "DXF A-WALL-INT dedup (excl. dup line)"),
    ("02.02", "02 Walls & Partitions", "A-101", "Internal Zones", "DEDUCT: Internal single door openings D-02..D-07 (0.90m x 2.10m)", 6, 0.90, None, 2.10, -1, "m2", "DXF A-DOOR 6x BLK_DOOR_900"),

    # Trade 03: Doors, Windows & Glazing
    ("03.01", "03 Doors & Windows", "A-101", "Main Entry", "Double leaf fire-rated entry door set 1200x2200mm, 60-min FRL incl. hardware", 1, 1.0, None, None, 1, "No.", "DXF Block BLK_DOOR_1200_DBL (D-01)"),
    ("03.02", "03 Doors & Windows", "A-101", "Internal Offices/Core", "Single leaf solid-core timber door set 900x2100mm (30/60-min & standard)", 6, 1.0, None, None, 1, "No.", "DXF Block BLK_DOOR_900 (D-02..D-07)"),
    ("03.03", "03 Doors & Windows", "A-101", "North & South Facades", "Aluminium double-glazed Low-E 24mm fixed/awning window unit 1800x1500mm", 7, 1.0, None, None, 1, "No.", "DXF Block BLK_WIN_1800 (7 units)"),

    # Trade 04: Floor Finishes & Ceilings
    ("04.01", "04 Finishes & Ceilings", "A-101", "Reception/Boardroom/Offices", "Commercial heavy-duty carpet tiles (incl. 5% cutting allowance in rate)", 1, 257.20, None, None, 1, "m2", "DXF A-FLOR-AREA closed polygons"),
    ("04.02", "04 Finishes & Ceilings", "A-101", "Server / WC / Kitchenette", "Slip-resistant porcelain floor tiles 600x600mm (R10 rating; incl. RFI-02 area)", 1, 82.80, None, None, 1, "m2", "Closed WC/Server + unclosed Store 27.3m2"),
    ("04.03", "04 Finishes & Ceilings", "A-102", "All Occupied Zones", "Suspended acoustic mineral-fibre ceiling grid 600x600mm @ +3.00m FFL", 1, 340.00, None, None, 1, "m2", "Net internal area across 7 rooms"),
    ("04.04", "04 Finishes & Ceilings", "A-101", "All Internal Walls", "Low-VOC acrylic paint system (1 sealer + 2 finish coats) to interior walls", 1, 372.50, None, None, 1, "m2", "2x internal walls + inner ext. wall face"),

    # Trade 05: MEP Fixtures (Allowance Schedule from CAD Blocks)
    ("05.01", "05 MEP Fixtures", "E-101", "Ceiling Grid L01", "Recessed 600x600mm LED Panel Luminaire 36W 4000K (Circuits L1-C1..C4)", 12, 1.0, None, None, 1, "No.", "DXF Block BLK_LED_600X600 (12 units)"),
    ("05.02", "05 MEP Fixtures", "M-101", "Ceiling Grid L01", "4-way ceiling supply air diffuser 450x450mm rated 140 L/s incl. plenum box", 8, 1.0, None, None, 1, "No.", "DXF Block BLK_DIFFUSER_450 (8 units)"),
]

BOQ_ITEMS = [
    # (boq_code, trade, description, unit, benchmark_rate_aud)
    ("01.01", "01 Concrete Frame", "Reinforced concrete columns 400x400mm (Grade N40, supply & pour)", "m3", 395.0),
    ("01.02", "01 Concrete Frame", "Reinforced concrete primary & secondary beams (Grade N40)", "m3", 415.0),
    ("01.03", "01 Concrete Frame", "Suspended reinforced concrete floor slab 200mm thick (Grade N32)", "m3", 365.0),
    ("01.04", "01 Concrete Frame", "Formwork to vertical RC columns (Class 2 finish)", "m2", 118.0),
    ("01.05", "01 Concrete Frame", "Formwork to RC beam soffits & sides", "m2", 125.0),
    ("01.06", "01 Concrete Frame", "Soffit formwork & propping to suspended RC slab", "m2", 96.0),
    ("02.01", "02 Walls & Partitions", "200mm insulated external block/precast wall (net after openings)", "m2", 185.0),
    ("02.02", "02 Walls & Partitions", "100mm acoustic stud drywall partition (net after openings)", "m2", 112.0),
    ("03.01", "03 Doors & Windows", "Double fire-rated entry door set 1200x2200mm (60-min FRL)", "No.", 2450.0),
    ("03.02", "03 Doors & Windows", "Single solid-core internal timber door set 900x2100mm", "No.", 1180.0),
    ("03.03", "03 Doors & Windows", "Aluminium Low-E double-glazed window 1800x1500mm", "No.", 1650.0),
    ("04.01", "04 Finishes & Ceilings", "Commercial heavy-duty carpet tiles incl. adhesive & 5% waste", "m2", 78.0),
    ("04.02", "04 Finishes & Ceilings", "Porcelain floor tiling 600x600mm (R10 slip rating)", "m2", 132.0),
    ("04.03", "04 Finishes & Ceilings", "Suspended acoustic ceiling grid 600x600mm", "m2", 84.0),
    ("04.04", "04 Finishes & Ceilings", "Interior low-VOC acrylic painting (1 sealer + 2 topcoats)", "m2", 24.0),
    ("05.01", "05 MEP Fixtures", "Recessed LED Panel 600x600mm 36W supply & install", "No.", 165.0),
    ("05.02", "05 MEP Fixtures", "HVAC Ceiling Diffuser 450x450mm (140 L/s) incl. plenum", "No.", 290.0),
]

RFI_ROWS = [
    (
        "RFI-01",
        "CRITICAL",
        "S-101 / A-101 (Bay B-C)",
        "CAD QA-01 detected dimension text manually overridden to '6500' while true CAD vector span measures 6,000 mm.",
        "Measured using true CAD vector geometry (6,000 mm). Do NOT tender on overridden text until Architect confirms.",
        "High (~+/-8% on Bay B-C beams & slab)",
    ),
    (
        "RFI-02",
        "CRITICAL",
        "A-101 (Kitchenette & Store)",
        "Room boundary polyline on layer A-FLOR-AREA is unclosed (CAD QA-04), causing naive CAD area tools to report 0.00 m2.",
        "Included estimated net area (27.31 m2) in BOQ item 04.02 & 04.03 based on bounding walls. Confirm finish type.",
        "Medium (~AUD 5,900 floor & ceiling)",
    ),
    (
        "RFI-03",
        "HIGH",
        "A-101 (Door D-07)",
        "Door block BLK_DOOR_900 at (9000, 10000) is non-uniformly scaled X=1.25 / Y=1.00 (CAD QA-06), displaying 1,125 mm leaf.",
        "Measured as standard 900 mm door per attribute WIDTH_MM='900'. Confirm whether widened 1,100 mm accessibility door is intended.",
        "Low (~AUD 450 hardware/leaf delta)",
    ),
    (
        "RFI-04",
        "MEDIUM",
        "S-102 (Suspended Slab)",
        "Floor slab structural thickness & reinforcement ratio not detailed on Level 01 architectural layout.",
        "Assumed 200 mm Grade N32 suspended slab for provisional concrete volume; reinforcement quoted separately in 1D Rebar Cut-List.",
        "Medium (confirm against Structural Spec)",
    ),
    (
        "RFI-05",
        "LOW",
        "A-101 (Internal Partitions)",
        "Duplicate overlapping wall line found along Grid B (CAD QA-02, L=9.80 m) plus stray linework on layers '0' and 'DEFPOINTS'.",
        "Deduplicated overlapping segment & excluded non-plot DEFPOINTS geometry to prevent double-counting ~30.4 m2 of drywall.",
        "Prevented ~AUD 3,400 over-measurement",
    ),
]


def apply_print_setup(ws, orientation: str = "landscape", fit_tall: int = 0, title_rows: str | None = None) -> None:
    ws.views.sheetView[0].view = "pageBreakPreview"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE if orientation == "landscape" else ws.ORIENTATION_PORTRAIT
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = fit_tall
    ws.print_options.horizontalCentered = True
    ws.page_margins.left = 0.6
    ws.page_margins.right = 0.5
    ws.page_margins.top = 0.55
    ws.page_margins.bottom = 0.85
    ws.oddFooter.right.text = "Page &P of &N"
    ws.oddFooter.left.text = "Metric Quantity Takeoff & Live BOQ (ASMM / NRM2 / SMM2)"
    if title_rows:
        ws.print_title_rows = title_rows
    ws.print_area = f"A1:{get_column_letter(ws.max_column)}{ws.max_row}"


def build_metric_boq(out_xlsx: Path, out_png: Path | None = None) -> None:
    wb = Workbook()
    navy = "0F2942"
    slate = "1E4E79"
    ice = "EBF5FB"
    zebra = "F8FAFC"
    input_bg = "DBEAFE"
    input_fg = "1E40AF"
    deduct_bg = "FEF2F2"
    deduct_fg = "991B1B"
    ok_bg = "DCFCE7"
    ok_fg = "166534"
    warn_bg = "FEF3C7"
    warn_fg = "92400E"

    thin = Side(border_style="thin", color="000000")
    med = Side(border_style="medium", color=navy)
    b_all = Border(left=thin, right=thin, top=thin, bottom=thin)
    b_tot = Border(left=thin, right=thin, top=med, bottom=med)

    f_title = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    f_sub = Font(name="Calibri", size=10, italic=True, color="E2E8F0")
    f_hdr = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    f_bold = Font(name="Calibri", size=10, bold=True, color="0F172A")
    f_data = Font(name="Calibri", size=10, color="0F172A")

    fill_navy = PatternFill("solid", fgColor=navy)
    fill_slate = PatternFill("solid", fgColor=slate)
    fill_ice = PatternFill("solid", fgColor=ice)
    fill_zebra = PatternFill("solid", fgColor=zebra)
    fill_input = PatternFill("solid", fgColor=input_bg)
    fill_deduct = PatternFill("solid", fgColor=deduct_bg)
    fill_ok = PatternFill("solid", fgColor=ok_bg)
    fill_warn = PatternFill("solid", fgColor=warn_bg)

    al_c = Alignment(horizontal="center", vertical="center", wrap_text=True)
    al_l = Alignment(horizontal="left", vertical="center", wrap_text=True)
    al_r = Alignment(horizontal="right", vertical="center", wrap_text=True)

    ws1 = wb.active
    ws1.title = "01_BOQ_Summary"
    ws2 = wb.create_sheet("02_Dimension_Takeoff")
    ws3 = wb.create_sheet("03_RFI_and_Assumptions")
    ws4 = wb.create_sheet("04_Trade_Dashboard")

    # ---------------------------------------------------------
    # SHEET 2: Dimension Takeoff (Audit-Trail QS Measurement Sheet)
    # ---------------------------------------------------------
    ws2.merge_cells("A1:L1")
    ws2["A1"] = "DIMENSION TAKEOFF SHEET — AUDIT-TRAIL MEASUREMENT (METRIC m / m2 / m3 / No.)"
    ws2["A1"].font = f_title
    ws2["A1"].fill = fill_navy
    ws2["A1"].alignment = al_l
    ws2.row_dimensions[1].height = 28

    ws2.merge_cells("A2:L2")
    ws2["A2"] = "Project: Bayside Commercial Pavilion (Synthetic Sample)  |  Standard: ASMM / NRM2 / SMM2  |  Red rows = Opening Deductions (-1 factor)"
    ws2["A2"].font = f_sub
    ws2["A2"].fill = fill_slate
    ws2["A2"].alignment = al_l
    ws2.row_dimensions[2].height = 21

    h2 = [
        "BOQ Code", "Trade", "Dwg Ref", "Grid / Zone", "Measurement Description",
        "No. (Timesing)", "Length (m)", "Width (m)", "Height (m)", "Factor",
        "Net Qty (Formula)", "Unit & Verification Source",
    ]
    ws2.row_dimensions[3].height = 27
    for c, h in enumerate(h2, start=1):
        cell = ws2.cell(row=3, column=c, value=h)
        cell.font = f_hdr
        cell.fill = fill_slate
        cell.alignment = al_c
        cell.border = b_all

    for idx, row in enumerate(TAKEOFF_LINES, start=1):
        r = 3 + idx
        boq_code, trade, dwg, grid, desc, timesing, L, W, H, sign, unit, src = row
        is_deduct = sign < 0
        lines_h = max(math.ceil(len(desc) / 38), math.ceil(len(src) / 26), 1)
        ws2.row_dimensions[r].height = max(23.0, lines_h * 15.0 + 7.0)

        # Live audit-trail multiplication formula handling blank W or H cleanly
        qty_formula = f'=F{r}*G{r}*IF(H{r}="",1,H{r})*IF(I{r}="",1,I{r})*J{r}'
        vals = [boq_code, trade, dwg, grid, desc, timesing, L, W, H, sign, qty_formula, f"[{unit}] {src}"]
        for c, v in enumerate(vals, start=1):
            cell = ws2.cell(row=r, column=c, value=v)
            cell.border = b_all
            if is_deduct:
                cell.fill = fill_deduct
                cell.font = Font(name="Calibri", size=10, italic=True, color=deduct_fg)
            else:
                cell.font = f_bold if c in (1, 11) else f_data
                if idx % 2 == 0:
                    cell.fill = fill_zebra

            if c in (1, 3, 6, 10):
                cell.alignment = al_c
                if c in (6, 10):
                    cell.number_format = "#,##0"
            elif c in (7, 8, 9, 11):
                cell.alignment = al_r
                cell.number_format = "#,##0.00"
            else:
                cell.alignment = al_l

    last_to_row = 3 + len(TAKEOFF_LINES)
    for c, w in enumerate([10, 20, 9, 18, 40, 12, 11, 10, 10, 8, 15, 30], start=1):
        ws2.column_dimensions[get_column_letter(c)].width = w

    # ---------------------------------------------------------
    # SHEET 1: Bill of Quantities Summary (100% SUMIFS Linked!)
    # ---------------------------------------------------------
    ws1.merge_cells("A1:H1")
    ws1["A1"] = "BILL OF QUANTITIES (METRIC BOQ — LIVE FORMULA & EDITABLE RATES)"
    ws1["A1"].font = f_title
    ws1["A1"].fill = fill_navy
    ws1["A1"].alignment = al_l
    ws1.row_dimensions[1].height = 30

    ws1.merge_cells("A2:H2")
    ws1["A2"] = "Project: Bayside Commercial Pavilion — Level 01 (24m x 15m)  |  Currency: AUD (Editable Rates in Blue Cells)  |  Standard: ASMM / NRM2"
    ws1["A2"].font = f_sub
    ws1["A2"].fill = fill_slate
    ws1["A2"].alignment = al_l
    ws1.row_dimensions[2].height = 22

    h1 = ["Item Code", "Trade Section", "Work Item Description", "Unit", "Net Quantity", "Unit Rate (AUD)", "Total Amount (AUD)", "% of Trade Total"]
    ws1.row_dimensions[4].height = 27
    for c, h in enumerate(h1, start=1):
        cell = ws1.cell(row=4, column=c, value=h)
        cell.font = f_hdr
        cell.fill = fill_slate
        cell.alignment = al_c
        cell.border = b_all

    first_boq_row = 5
    last_boq_row = first_boq_row + len(BOQ_ITEMS) - 1
    direct_sub_row = last_boq_row + 1

    # Also compute static values for PNG visualization
    static_trade_totals: dict[str, float] = {}
    static_qty_by_code: dict[str, float] = {}
    for row in TAKEOFF_LINES:
        bc, _, _, _, _, t_n, L, W, H, sgn, _, _ = row
        q_val = t_n * L * (W if W is not None else 1.0) * (H if H is not None else 1.0) * sgn
        static_qty_by_code[bc] = static_qty_by_code.get(bc, 0.0) + q_val

    for idx, (code, trade, desc, unit, rate) in enumerate(BOQ_ITEMS, start=1):
        r = first_boq_row + idx - 1
        ws1.row_dimensions[r].height = 23.5
        amt_static = static_qty_by_code.get(code, 0.0) * rate
        static_trade_totals[trade] = static_trade_totals.get(trade, 0.0) + amt_static

        vals = [
            code,
            trade,
            desc,
            unit,
            f"=SUMIFS('02_Dimension_Takeoff'!$K$4:$K${last_to_row}, '02_Dimension_Takeoff'!$A$4:$A${last_to_row}, A{r})",
            rate,
            f"=E{r}*F{r}",
            f"=G{r}/$G${direct_sub_row}",
        ]
        for c, v in enumerate(vals, start=1):
            cell = ws1.cell(row=r, column=c, value=v)
            cell.border = b_all
            if c == 6:
                cell.fill = fill_input
                cell.font = Font(name="Calibri", size=10, bold=True, color=input_fg)
                cell.alignment = al_r
                cell.number_format = "$#,##0.00"
            elif c == 5:
                cell.font = f_bold
                cell.alignment = al_r
                cell.number_format = "#,##0.00" if unit != "No." else "#,##0"
            elif c == 7:
                cell.font = f_bold
                cell.alignment = al_r
                cell.number_format = "$#,##0"
            elif c == 8:
                cell.font = f_data
                cell.alignment = al_r
                cell.number_format = "0.0%"
            elif c in (1, 4):
                cell.font = f_bold if c == 1 else f_data
                cell.alignment = al_c
            else:
                cell.font = f_data
                cell.alignment = al_l
            if c != 6 and idx % 2 == 0:
                cell.fill = fill_zebra

    # Cost Summary Footer Block (Direct Cost -> Preliminaries -> Contingency -> GST -> Grand Total)
    summary_rows = [
        (direct_sub_row, "DIRECT TRADE WORKS SUB-TOTAL", f"=SUM(G{first_boq_row}:G{last_boq_row})", None, fill_ice, b_tot, True),
        (direct_sub_row + 1, "Preliminaries & Site Overheads (Editable % in F)", f"=G{direct_sub_row}*F{direct_sub_row+1}", 0.08, fill_zebra, b_all, False),
        (direct_sub_row + 2, "Design & Takeoff Contingency (Editable % in F)", f"=G{direct_sub_row}*F{direct_sub_row+2}", 0.05, fill_zebra, b_all, False),
        (direct_sub_row + 3, "SUB-TOTAL EXCLUDING GST / VAT", f"=SUM(G{direct_sub_row}:G{direct_sub_row+2})", None, fill_ice, b_tot, True),
        (direct_sub_row + 4, "GST / VAT Allowance (AU 10% / SG 9% / UK 20% — Editable)", f"=G{direct_sub_row+3}*F{direct_sub_row+4}", 0.10, fill_zebra, b_all, False),
        (direct_sub_row + 5, "ESTIMATED GRAND TOTAL (INCL. GST)", f"=G{direct_sub_row+3}+G{direct_sub_row+4}", None, fill_ok, b_tot, True),
    ]
    for r, label, formula, pct_val, bg, bdr, is_b in summary_rows:
        ws1.row_dimensions[r].height = 25 if is_b else 22.5
        ws1.merge_cells(start_row=r, start_column=1, end_row=r, end_column=5)
        ws1.cell(row=r, column=1, value=label).font = Font(name="Calibri", size=10.5 if is_b else 10, bold=is_b, color=ok_fg if bg == fill_ok else navy)
        ws1.cell(row=r, column=1).alignment = al_r
        if pct_val is not None:
            cp = ws1.cell(row=r, column=6, value=pct_val)
            cp.fill = fill_input
            cp.font = Font(name="Calibri", size=10, bold=True, color=input_fg)
            cp.alignment = al_r
            cp.number_format = "0.0%"
        cg = ws1.cell(row=r, column=7, value=formula)
        cg.font = Font(name="Calibri", size=11 if bg == fill_ok else 10, bold=True, color=ok_fg if bg == fill_ok else navy)
        cg.alignment = al_r
        cg.number_format = "$#,##0"
        ws1.cell(row=r, column=8, value="100.0%" if r == direct_sub_row else "").alignment = al_r
        for c in range(1, 9):
            ws1.cell(row=r, column=c).border = bdr
            if not (pct_val is not None and c == 6):
                ws1.cell(row=r, column=c).fill = bg

    for c, w in enumerate([11, 21, 46, 8, 14, 16, 18, 15], start=1):
        ws1.column_dimensions[get_column_letter(c)].width = w

    # ---------------------------------------------------------
    # SHEET 3: RFI & Assumptions Register ("Assume & Disclose")
    # ---------------------------------------------------------
    ws3.merge_cells("A1:F1")
    ws3["A1"] = "TAKEOFF ASSUMPTIONS & RFI REGISTER (ASSUME & DISCLOSE PROTOCOL)"
    ws3["A1"].font = f_title
    ws3["A1"].fill = fill_navy
    ws3["A1"].alignment = al_l
    ws3.row_dimensions[1].height = 28

    h3 = ["RFI ID", "Priority", "Drawing / Location", "Drawing Discrepancy / Ambiguity", "Assumed Basis Used in BOQ", "Estimated Commercial Risk"]
    ws3.row_dimensions[3].height = 26
    for c, h in enumerate(h3, start=1):
        cell = ws3.cell(row=3, column=c, value=h)
        cell.font = f_hdr
        cell.fill = fill_slate
        cell.alignment = al_c
        cell.border = b_all

    for idx, (rid, prio, loc, issue, basis, risk) in enumerate(RFI_ROWS, start=1):
        r = 3 + idx
        max_l = max(math.ceil(len(issue) / 42), math.ceil(len(basis) / 42), 1)
        ws3.row_dimensions[r].height = max(28.0, max_l * 15.5 + 10.0)
        vals = [rid, prio, loc, issue, basis, risk]
        for c, v in enumerate(vals, start=1):
            cell = ws3.cell(row=r, column=c, value=v)
            cell.border = b_all
            if c == 2:
                cell.alignment = al_c
                if prio == "CRITICAL":
                    cell.fill = fill_deduct
                    cell.font = Font(name="Calibri", size=10, bold=True, color=deduct_fg)
                elif prio in ("HIGH", "MEDIUM"):
                    cell.fill = fill_warn
                    cell.font = Font(name="Calibri", size=10, bold=True, color=warn_fg)
                else:
                    cell.fill = fill_ok
                    cell.font = Font(name="Calibri", size=10, bold=True, color=ok_fg)
            elif c == 1:
                cell.font = f_bold
                cell.alignment = al_c
            else:
                cell.font = f_data
                cell.alignment = al_l
                if idx % 2 == 0:
                    cell.fill = fill_zebra

    for c, w in enumerate([10, 12, 22, 44, 44, 28], start=1):
        ws3.column_dimensions[get_column_letter(c)].width = w

    # ---------------------------------------------------------
    # SHEET 4: Trade Roll-Up Dashboard + Native Bar Chart
    # ---------------------------------------------------------
    ws4.merge_cells("A1:F1")
    ws4["A1"] = "TRADE COST BREAKDOWN & METRIC BENCHMARK (AUD / m2 GFA)"
    ws4["A1"].font = f_title
    ws4["A1"].fill = fill_navy
    ws4["A1"].alignment = al_l
    ws4.row_dimensions[1].height = 28

    ws4["A3"] = "Gross Floor Area (GFA m2):"
    ws4["A3"].font = f_bold
    ws4["A3"].alignment = al_l
    ws4["B3"] = 360.0
    ws4["B3"].fill = fill_input
    ws4["B3"].font = Font(name="Calibri", size=10, bold=True, color=input_fg)
    ws4["B3"].alignment = al_r
    ws4["B3"].number_format = "#,##0.0"
    ws4["B3"].border = b_all
    ws4.row_dimensions[3].height = 23

    h4 = ["Trade Section", "Line Items", "Trade Total (AUD)", "Cost / m2 GFA (AUD)", "% Share", "Measurement Standard"]
    ws4.row_dimensions[5].height = 26
    for c, h in enumerate(h4, start=1):
        cell = ws4.cell(row=5, column=c, value=h)
        cell.font = f_hdr
        cell.fill = fill_slate
        cell.alignment = al_c
        cell.border = b_all

    trades = sorted(static_trade_totals.keys())
    tot_tr_row = 6 + len(trades)
    for idx, tr in enumerate(trades, start=1):
        r = 5 + idx
        ws4.row_dimensions[r].height = 23
        vals = [
            tr,
            f"=COUNTIF('01_BOQ_Summary'!$B${first_boq_row}:$B${last_boq_row}, A{r})",
            f"=SUMIFS('01_BOQ_Summary'!$G${first_boq_row}:$G${last_boq_row}, '01_BOQ_Summary'!$B${first_boq_row}:$B${last_boq_row}, A{r})",
            f"=C{r}/$B$3",
            f"=C{r}/$C${tot_tr_row}",
            "ASMM / NRM2 / SMM2 Metric",
        ]
        for c, v in enumerate(vals, start=1):
            cell = ws4.cell(row=r, column=c, value=v)
            cell.border = b_all
            cell.font = f_bold if c in (1, 3) else f_data
            if idx % 2 == 0:
                cell.fill = fill_zebra
            if c == 2:
                cell.alignment = al_c
                cell.number_format = "#,##0"
            elif c in (3, 4):
                cell.alignment = al_r
                cell.number_format = "$#,##0"
            elif c == 5:
                cell.alignment = al_r
                cell.number_format = "0.0%"
            else:
                cell.alignment = al_l

    ws4.row_dimensions[tot_tr_row].height = 25
    ws4.cell(row=tot_tr_row, column=1, value="DIRECT TRADE TOTAL").font = f_bold
    ws4.cell(row=tot_tr_row, column=2, value=f"=SUM(B6:B{tot_tr_row-1})").alignment = al_c
    ws4.cell(row=tot_tr_row, column=3, value=f"=SUM(C6:C{tot_tr_row-1})").number_format = "$#,##0"
    ws4.cell(row=tot_tr_row, column=4, value=f"=C{tot_tr_row}/$B$3").number_format = "$#,##0"
    ws4.cell(row=tot_tr_row, column=5, value=f"=SUM(E6:E{tot_tr_row-1})").number_format = "0.0%"
    ws4.cell(row=tot_tr_row, column=6, value="Reconciles 100% with Sheet 01").font = Font(name="Calibri", size=9, italic=True)
    for c in range(1, 7):
        ws4.cell(row=tot_tr_row, column=c).fill = fill_ice
        ws4.cell(row=tot_tr_row, column=c).border = b_tot
        if c in (2, 3, 4, 5):
            ws4.cell(row=tot_tr_row, column=c).font = f_bold
        if c in (3, 4, 5):
            ws4.cell(row=tot_tr_row, column=c).alignment = al_r

    chart = BarChart()
    chart.type = "bar"
    chart.style = 10
    chart.title = "Direct Construction Cost by Trade (AUD)"
    chart.title.overlay = False
    chart.legend = None
    chart.x_axis.delete = False
    chart.y_axis.delete = False
    chart.x_axis.tickLblPos = "low"
    chart.y_axis.tickLblPos = "low"
    d_ref = Reference(ws4, min_col=3, min_row=5, max_row=tot_tr_row - 1)
    c_ref = Reference(ws4, min_col=1, min_row=6, max_row=tot_tr_row - 1)
    chart.add_data(d_ref, titles_from_data=True)
    chart.set_categories(c_ref)
    chart.width = 23
    chart.height = 8.4
    ws4.add_chart(chart, "A13")
    ws4.cell(row=31, column=1, value="All quantities trace to audited DXF/PDF dimension rows with explicit opening deductions.").font = Font(
        name="Calibri", size=9, italic=True, color="475569"
    )
    ws4.row_dimensions[31].height = 20

    for c, w in enumerate([26, 13, 18, 19, 12, 28], start=1):
        ws4.column_dimensions[get_column_letter(c)].width = w

    apply_print_setup(ws1, orientation="landscape", fit_tall=1, title_rows="1:4")
    apply_print_setup(ws2, orientation="landscape", fit_tall=0, title_rows="1:3")
    apply_print_setup(ws3, orientation="landscape", fit_tall=1, title_rows="1:3")
    apply_print_setup(ws4, orientation="landscape", fit_tall=1)

    out_xlsx.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_xlsx)
    print(f"[OK] Exported Metric BOQ & Dimension Takeoff Workbook: {out_xlsx}")

    if out_png:
        fig, ax = plt.subplots(figsize=(11.5, 5.6))
        fig.patch.set_facecolor("#0F172A")
        ax.set_facecolor("#1E293B")
        labels = list(reversed(trades))
        values = [static_trade_totals[t] for t in labels]
        total_dir = sum(values)
        colors = ["#38BDF8", "#34D399", "#FBBF24", "#A78BFA", "#FB7185"]
        bars = ax.barh(labels, values, color=colors[: len(labels)], height=0.58, edgecolor="#0F172A")
        for bar, val in zip(bars, values):
            pct = val / total_dir * 100
            ax.text(
                val + total_dir * 0.012,
                bar.get_y() + bar.get_height() / 2,
                f"AUD {val:,.0f}  ({pct:.1f}%)",
                va="center",
                color="#F8FAFC",
                fontsize=9.5,
                fontweight="bold",
            )
        ax.set_xlim(0, max(values) * 1.32)
        ax.set_xlabel("Direct Trade Amount (AUD)", color="#CBD5E1", fontsize=10)
        ax.set_title(
            f"METRIC QUANTITY TAKEOFF & BOQ SUMMARY (ASMM / NRM2) — DIRECT TOTAL: AUD {total_dir:,.0f} ({total_dir/360:,.0f}/m2)",
            color="#38BDF8",
            fontsize=11.5,
            fontweight="bold",
            pad=12,
        )
        ax.tick_params(colors="#F8FAFC", labelsize=9.5)
        ax.grid(axis="x", color="#334155", linestyle="--", alpha=0.5)
        for sp in ax.spines.values():
            sp.set_color("#334155")
        plt.tight_layout(pad=1.6)
        out_png.parent.mkdir(parents=True, exist_ok=True)
        fig.savefig(out_png, dpi=220, facecolor=fig.get_facecolor())
        plt.close(fig)
        print(f"[OK] Exported Metric BOQ Preview PNG: {out_png}")


def main() -> None:
    parser = argparse.ArgumentParser(description="Generate Metric Quantity Takeoff & Live-Formula Excel BOQ sample.")
    parser.add_argument(
        "--out-xlsx",
        type=Path,
        default=Path(__file__).resolve().parent / "sample_output" / "sample_metric_boq_nrm2_asmm.xlsx",
        help="Output Excel BOQ path.",
    )
    parser.add_argument(
        "--out-png",
        type=Path,
        default=Path(__file__).resolve().parent / "sample_output" / "sample_boq_preview.png",
        help="Output visual PNG summary path.",
    )
    args = parser.parse_args()
    build_metric_boq(args.out_xlsx, args.out_png)


if __name__ == "__main__":
    main()
