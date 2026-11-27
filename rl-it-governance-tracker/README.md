# Omni-Channel IT Portfolio & Vendor Governance Tracker

> **Disclaimer:** Simulated FY2026 dataset modeled on a global omni-channel retail IT team. Not affiliated with Ralph Lauren. Contains zero real company data. All ₹ figures are illustrative, not real savings.

An Excel governance tracker for a retail IT operations team. Python generates and cleans the data and builds the workbook. **Every flag, total and saving in it is a live Excel formula.** Change a threshold on the Cover tab and the whole workbook recalculates.

## What it does
| Area | Question it answers | Key formulas |
|---|---|---|
| **Portfolio** (30 projects) | Which projects are over budget or late? | `IF/OR` RAG status driven by Cover thresholds, `TODAY()` |
| **PO_Recon** (150 POs, 200 invoices) | Are we paying invoices we shouldn't? | `SUMIFS` (partial installments), `INDEX/MATCH` + `IFERROR`, `COUNTIFS` |
| **SaaS_Audit** (20 licences) | Where are we paying for unused seats? What renews soon? | Utilization %, savings, renewal countdown |
| **Exec_Summary** | 3 findings, ₹ impact, 3 actions | Live text built with `&`, `COUNTIF`, `SUMIF`, `TEXT` |

## Two kinds of data errors (by design)
| Type | Examples | Handled by |
|---|---|---|
| **Format** | Region typos (`apac`, `Asia Pac`, `EU`), mixed date formats, blank / mis-cased vendor names | Python `clean_data.py` → logged on **DQ_Log** (100 fixes) |
| **Business** | 6 duplicate invoices, 8 overbilled POs, 4 invoices with no valid PO | **Kept** in the data → caught live by Excel on **PO_Recon** |

## Run it
```bash
pip install -r requirements.txt
python scripts/generate_data.py    # data/raw/   messy CSVs (seed 42)
python scripts/clean_data.py       # data/clean/ fixed CSVs + dq_log.csv
python scripts/build_workbook.py   # output/IT_Governance_Tracker.xlsx (formulas)
powershell -ExecutionPolicy Bypass -File scripts/add_dashboard.ps1   # Pivots, charts, slicers
```
`add_dashboard.ps1` needs Windows + desktop Excel (openpyxl can't create Pivot Tables or slicers). Close the workbook before running it. Re-running `build_workbook.py` wipes the Dashboard, so always run both.

**Dashboard:** 4 KPI cards · RAG by Region (stacked column) · Overbilled ₹ by Vendor (bar) · SaaS savings by Vendor (bar) · Region & Channel slicers.

## Live what-if demo (Cover tab)
| Cell | Threshold | Try this | What changes |
|---|---|---|---|
| C5 | Red budget % (10%) | → 7% | Amber projects turn Red |
| C6 | SaaS utilization cutoff (70%) | → 85% | More licences Underutilized, savings rise |
| C7 | Renewal alert days (60) | → 120 | More renewals flagged |
| C8 | Amber budget % (5%) | → 8% | Fewer Amber projects |
| C9 | Deadline warning days (30) | → 90 | More projects Amber |

After any change, use **Data → Refresh All** so the Dashboard Pivot Tables update too.

## Folder layout
```
rl-it-governance-tracker/
├── data/raw/        messy generated CSVs
├── data/clean/      format-cleaned CSVs + dq_log.csv
├── scripts/         generate_data.py, clean_data.py, build_workbook.py
├── output/          IT_Governance_Tracker.xlsx
├── CLAUDE.md
└── README.md
```

**Tools:** Python (pandas, openpyxl), Microsoft Excel (formulas, Tables, conditional formatting, Pivot Tables, slicers).
