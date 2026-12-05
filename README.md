# Metric Construction Quantity Takeoff & Live-Formula Excel BOQ (ASMM / NRM2 / SMM2)

Clean, audit-trail **Metric Quantity Takeoff** (`m`, `m2`, `m3`, `No.`) structured specifically for **Quantity Surveyors, Estimators, and Main Contractors** in **Australia (ASMM), the UK (RICS NRM2), and Singapore (SMM2)**.

> **Free Online Engineering Calculators:** [5 Browser-Local AEC Takeoff & Steel Calculators](https://dat53xd9-arch.github.io/aec-engineering-calculators/)
> **Need 3 Complete Production BOQ Workbooks (Office NRM2 GBP + Villa ASMM AUD + PEB Warehouse USD) with 3-Subcontractor Bid-Leveling & Outlier Flags?** → [**Get Metric BOQ Master Kit PRO ($39)**](https://buy.polar.sh/polar_cl_WTo3gTam2fqsdGnq2nmJWfJv5EwnTXUTJchGx1ugh0l) | [**1D Rebar & Steel Optimizer PRO v1.1 ($29)**](https://buy.polar.sh/polar_cl_R9cUEoqqpzDx6vg0GOeUJP4K2YyHy3eW3Eg702BjrG8)

![Metric BOQ Trade Breakdown](sample_output/sample_boq_preview.png)

---

## What Makes This Takeoff Tender-Ready

Unlike black-box hardcoded spreadsheets, every figure in this workbook is **100% live-formula linked and auditable**:
1. **`01_BOQ_Summary`** — Trade-by-trade Bill of Quantities pulling quantities dynamically via `SUMIFS` from the Dimension Takeoff sheet, with editable blue cells for **Unit Rates**, **Preliminaries %**, **Contingency %**, and **GST / VAT %**.
2. **`02_Dimension_Takeoff`** — Authentic QS measurement sheet showing `Drawing Ref`, `Grid / Zone`, `Timesing`, `Length`, `Width`, `Height`, and explicit **Opening Deduction Rows (`-1` factor)** for doors and windows.
3. **`03_RFI_and_Assumptions`** — **"Assume & Disclose" RFI Register** documenting every CAD/PDF ambiguity (overridden dimension text, unclosed room polylines, scaled blocks, unstated slab thickness) with its exact assumed basis and cost risk.
4. **`04_Trade_Dashboard`** — Automatic `COUNTIF` / `SUMIFS` trade roll-up, `Cost per m2 GFA`, and native Excel Trade Cost chart.

---

## Quick Start

```bash
pip install -r requirements.txt
python generate_metric_boq_demo.py
```

Generates:
- `sample_output/sample_metric_boq_nrm2_asmm.xlsx` (4 print-ready A4 Landscape sheets)
- `sample_output/sample_boq_preview.png` (High-res Trade Summary Chart)

---

## Free 1-Sheet Sample Takeoff (24h Async Turnaround)

Evaluating takeoff support for an upcoming Metric tender in **Australia, the UK, or Singapore**?
Send **1 sample PDF or DXF drawing** — receive a clean live-formula Excel BOQ + RFI sheet within **24 hours** (zero meetings required).

## License

MIT License — sample project (*Bayside Commercial Pavilion*) is 100% synthetic.
