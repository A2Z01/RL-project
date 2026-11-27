"""
build_workbook.py  -  STEP 3 of 3
==================================
Builds output/IT_Governance_Tracker.xlsx from data/clean/*.csv using openpyxl.

GOLDEN RULE: Python writes DATA and live Excel FORMULAS. It never calculates a
flag, total or saving itself. Open the file in Excel and every number is a
working formula you can click on and explain.

All thresholds live on the Cover tab (C5:C9). Every IF formula points to
them with absolute references (Cover!$C$5), so changing one cell updates the
whole workbook.

Run:  python scripts/build_workbook.py
"""

from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo

ROOT = Path(__file__).resolve().parent.parent
CLEAN_DIR = ROOT / "data" / "clean"
OUT_DIR = ROOT / "output"
OUT_DIR.mkdir(parents=True, exist_ok=True)
OUT_FILE = OUT_DIR / "IT_Governance_Tracker.xlsx"

DISCLAIMER = ("DISCLAIMER: Simulated FY2026 dataset modeled on a global omni-channel retail IT team. "
              "Not affiliated with Ralph Lauren. Contains zero real company data. "
              "All ₹ figures are illustrative, not real savings.")

# ---------------------------------------------------------------------------
# Styles
# ---------------------------------------------------------------------------
NAVY = "041E42"
TITLE_FONT = Font(size=16, bold=True, color=NAVY)
NOTE_FONT = Font(italic=True, size=9, color="595959")
BOLD = Font(bold=True)
INPUT_FILL = PatternFill("solid", fgColor="FFF2CC")       # yellow = "you can change me"
KPI_FILL = PatternFill("solid", fgColor="DDEBF7")
WRAP = Alignment(wrap_text=True, vertical="top")

INR = '"₹"#,##0'
INR_SIGNED = '"₹"#,##0;[Red]-"₹"#,##0'
PCT = "0.0%"
DATE = "dd-mmm-yyyy"

RED = (PatternFill("solid", fgColor="FFC7CE"), Font(color="9C0006", bold=True))
AMBER = (PatternFill("solid", fgColor="FFEB9C"), Font(color="9C5700", bold=True))
GREEN = (PatternFill("solid", fgColor="C6EFCE"), Font(color="006100", bold=True))


# ---------------------------------------------------------------------------
# Helper functions
# ---------------------------------------------------------------------------
def add_table(ws, ref, name):
    """Turn a range into an Excel Table (needed later for Pivots + Slicers)."""
    table = Table(displayName=name, ref=ref)
    table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    ws.add_table(table)


def write_headers(ws, row, first_col, headers):
    for i, h in enumerate(headers):
        ws.cell(row=row, column=first_col + i, value=h).font = BOLD


def set_widths(ws, widths):
    """widths = {"A": 12, "B": 30, ...}"""
    for col, w in widths.items():
        ws.column_dimensions[col].width = w


def colour_text_rule(ws, cell_range, text, style):
    """Conditional format: colour the cell when it equals `text`."""
    fill, font = style
    ws.conditional_formatting.add(
        cell_range, CellIsRule(operator="equal", formula=[f'"{text}"'], fill=fill, font=font))


def title(ws, text, note):
    ws["A1"] = text
    ws["A1"].font = TITLE_FONT
    ws["A2"] = note
    ws["A2"].font = NOTE_FONT


def to_date(value):
    return pd.Timestamp(value).date()


# ---------------------------------------------------------------------------
# Load clean data
# ---------------------------------------------------------------------------
def load(name):
    return pd.read_csv(CLEAN_DIR / name, dtype=str, keep_default_na=False)


projects = load("projects.csv")
pos = load("purchase_orders.csv")
invoices = load("invoices.csv")
saas = load("saas_licences.csv")
dq = load("dq_log.csv")

wb = Workbook()

# ===========================================================================
# TAB 0: Cover  (disclaimer + LIVE threshold inputs in C5:C9)
# ===========================================================================
ws = wb.active
ws.title = "Cover"
ws["B1"] = "Omni-Channel IT Portfolio & Vendor Governance Tracker"
ws["B1"].font = Font(size=20, bold=True, color=NAVY)
ws["B2"] = DISCLAIMER
ws["B2"].font = Font(italic=True, color="C00000")
ws["B2"].alignment = WRAP
ws.merge_cells("B2:D2")
ws.row_dimensions[2].height = 48

write_headers(ws, 4, 2, ["Threshold (change the yellow cells)", "Value", "What it controls"])
inputs = [
    # row, label, value, number format, explanation
    (5, "Red_Budget_Threshold", 0.10, "0%", "Portfolio: RED if spend is over budget by MORE than this"),
    (6, "SaaS_Utilization_Cutoff", 0.70, "0%", "SaaS_Audit: Underutilized if seats_used / seats_paid is BELOW this"),
    (7, "Renewal_Alert_Days", 60, "0", "SaaS_Audit: Renew Soon if renewal is within this many days"),
    (8, "Amber_Budget_Threshold", 0.05, "0%", "Portfolio: AMBER if spend is over budget by MORE than this"),
    (9, "Deadline_Warning_Days", 30, "0", "Portfolio: AMBER if deadline is within this many days"),
]
for row, label, value, fmt, help_text in inputs:
    ws.cell(row=row, column=2, value=label).font = BOLD
    c = ws.cell(row=row, column=3, value=value)
    c.number_format = fmt
    c.fill = INPUT_FILL
    c.font = Font(bold=True, size=12)
    ws.cell(row=row, column=4, value=help_text)

# Stop typos in the input cells
dv_pct = DataValidation(type="decimal", operator="between", formula1="0", formula2="1",
                        showErrorMessage=True, error="Enter a % between 0% and 100%")
dv_days = DataValidation(type="whole", operator="between", formula1="0", formula2="365",
                         showErrorMessage=True, error="Enter whole days between 0 and 365")
ws.add_data_validation(dv_pct)
ws.add_data_validation(dv_days)
for ref in ("C5", "C6", "C8"):
    dv_pct.add(ref)
for ref in ("C7", "C9"):
    dv_days.add(ref)

ws["B11"] = "TAB GUIDE"
ws["B11"].font = Font(bold=True, size=12, color=NAVY)
guide = [
    ("Cover", "Disclaimer + the 5 live thresholds above"),
    ("Raw_Data", "Cleaned purchase orders (left) and invoices (right). Business errors kept on purpose"),
    ("DQ_Log", "Every format fix Python made (region typos, dates, vendor names)"),
    ("Portfolio", "30 projects with live budget variance and RAG status"),
    ("PO_Recon", "PO vs invoice reconciliation: Overbilled / Duplicate / Missing PO flags"),
    ("SaaS_Audit", "20 licences: utilization, savings potential, renewal alerts"),
    ("Dashboard", "KPI cards, 3 Pivot Tables + charts, Region/Channel slicers (added by add_dashboard.ps1)"),
    ("Exec_Summary", "3 findings, ₹ impact and 3 actions - all live formulas"),
]
for i, (tab, desc) in enumerate(guide):
    ws.cell(row=12 + i, column=2, value=tab).font = BOLD
    ws.cell(row=12 + i, column=3, value=desc)

ws["B21"] = "60-SECOND LIVE DEMO"
ws["B21"].font = Font(bold=True, size=12, color=NAVY)
demo = [
    "1. Note the Red count on Exec_Summary.",
    "2. Tighten C5 from 10% to 7%  ->  Amber projects over 7% turn Red; Exec_Summary updates instantly.",
    "3. Change C6 from 70% to 85%  ->  more licences become Underutilized, savings go up.",
    "4. Change C7 from 60 to 120   ->  more SaaS renewals turn to Renew Soon.",
    "5. On Dashboard: Data > Refresh All so the Pivot Tables pick up the new values.",
]
for i, line in enumerate(demo):
    ws.cell(row=22 + i, column=2, value=line)
set_widths(ws, {"A": 3, "B": 34, "C": 14, "D": 70})

# ===========================================================================
# TAB 1: Raw_Data  (POs in A:I, invoices in K:O)
# ===========================================================================
ws = wb.create_sheet("Raw_Data")
po_headers = ["PO ID", "Project ID", "Vendor", "Brand", "Channel", "Region",
              "Category", "PO Date", "PO Amount"]
inv_headers = ["Invoice ID", "Inv PO ID", "Inv Vendor", "Invoice Date", "Invoice Amount"]
write_headers(ws, 1, 1, po_headers)     # A..I
write_headers(ws, 1, 11, inv_headers)   # K..O

for r, row in enumerate(pos.itertuples(index=False), start=2):
    values = [row.po_id, row.project_id, row.vendor, row.brand, row.channel, row.region,
              row.category, to_date(row.po_date), int(row.po_amount_inr)]
    for c, v in enumerate(values, start=1):
        ws.cell(row=r, column=c, value=v)
    ws.cell(row=r, column=8).number_format = DATE
    ws.cell(row=r, column=9).number_format = INR

for r, row in enumerate(invoices.itertuples(index=False), start=2):
    values = [row.invoice_id, row.po_id, row.vendor, to_date(row.invoice_date), int(row.amount_inr)]
    for c, v in enumerate(values, start=11):
        ws.cell(row=r, column=c, value=v)
    ws.cell(row=r, column=14).number_format = DATE
    ws.cell(row=r, column=15).number_format = INR

PO_LAST = len(pos) + 1          # last data row of the PO table
INV_LAST = len(invoices) + 1    # last data row of the invoice table
add_table(ws, f"A1:I{PO_LAST}", "tblPO")
add_table(ws, f"K1:O{INV_LAST}", "tblInvoices")
ws.freeze_panes = "A2"
set_widths(ws, {"A": 10, "B": 10, "C": 20, "D": 20, "E": 12, "F": 15, "G": 23, "H": 13, "I": 13,
                "J": 3, "K": 12, "L": 11, "M": 20, "N": 13, "O": 15})

# Absolute ranges used by formulas on other tabs
R_PO_ID = f"Raw_Data!$A$2:$A${PO_LAST}"
R_PO_AMT = f"Raw_Data!$I$2:$I${PO_LAST}"
R_INV_PO = f"Raw_Data!$L$2:$L${INV_LAST}"
R_INV_AMT = f"Raw_Data!$O$2:$O${INV_LAST}"

# ===========================================================================
# TAB 2: DQ_Log  (what Python fixed)
# ===========================================================================
ws = wb.create_sheet("DQ_Log")
title(ws, "Data Quality Log - format fixes made by clean_data.py",
      "Business errors (duplicates, overbilling, missing POs) were NOT fixed here - see PO_Recon.")
dq_headers = ["Log ID", "Table", "Record ID", "Column", "Issue Type", "Original Value", "Cleaned Value"]
write_headers(ws, 4, 1, dq_headers)
for r, row in enumerate(dq.itertuples(index=False), start=5):
    for c, v in enumerate(row, start=1):
        ws.cell(row=r, column=c, value=v)
DQ_LAST = 4 + len(dq)
add_table(ws, f"A4:G{DQ_LAST}", "tblDQ")

# Summary by issue type (live COUNTIF)
write_headers(ws, 4, 9, ["Issue Type", "Count"])
for i, issue in enumerate(sorted(dq["issue_type"].unique())):
    ws.cell(row=5 + i, column=9, value=issue)
    ws.cell(row=5 + i, column=10, value=f"=COUNTIF($E$5:$E${DQ_LAST},I{5 + i})")
total_row = 5 + dq["issue_type"].nunique()
ws.cell(row=total_row, column=9, value="Total").font = BOLD
ws.cell(row=total_row, column=10, value=f"=SUM(J5:J{total_row - 1})").font = BOLD
ws.freeze_panes = "A5"
set_widths(ws, {"A": 9, "B": 16, "C": 12, "D": 13, "E": 25, "F": 17, "G": 17, "H": 3, "I": 25, "J": 8})

# ===========================================================================
# TAB 3: Portfolio  (RAG status driven by Cover thresholds)
# ===========================================================================
ws = wb.create_sheet("Portfolio")
title(ws, "IT Project Portfolio - Budget & Deadline RAG",
      "RAG uses Cover!$C$5 (Red %), Cover!$C$8 (Amber %), Cover!$C$9 (warning days). Change them on Cover.")
headers = ["Project ID", "Project Name", "Brand", "Channel", "Region", "Owner", "Start Date",
           "Deadline", "Budget", "Actual Spend", "Variance", "Variance %", "Days to Deadline",
           "RAG", "RAG Reason"]
write_headers(ws, 4, 1, headers)
FIRST = 5
for i, row in enumerate(projects.itertuples(index=False)):
    r = FIRST + i
    values = [row.project_id, row.project_name, row.brand, row.channel, row.region, row.owner,
              to_date(row.start_date), to_date(row.deadline),
              int(row.budget_inr), int(row.actual_spend_inr)]
    for c, v in enumerate(values, start=1):
        ws.cell(row=r, column=c, value=v)
    # --- live formulas ---
    ws[f"K{r}"] = f"=J{r}-I{r}"                                   # ₹ over/under budget
    ws[f"L{r}"] = f"=IF(I{r}=0,0,K{r}/I{r})"                       # % over/under budget
    ws[f"M{r}"] = f"=H{r}-TODAY()"                                 # negative = late
    ws[f"N{r}"] = (f'=IF(OR(L{r}>Cover!$C$5,M{r}<0),"Red",'
                   f'IF(OR(L{r}>Cover!$C$8,M{r}<=Cover!$C$9),"Amber","Green"))')
    ws[f"O{r}"] = (f'=IF(M{r}<0,"Past deadline",'
                   f'IF(L{r}>Cover!$C$5,"Over budget (Red limit)",'
                   f'IF(L{r}>Cover!$C$8,"Over budget (Amber limit)",'
                   f'IF(M{r}<=Cover!$C$9,"Deadline approaching","On track"))))')
    ws[f"G{r}"].number_format = DATE
    ws[f"H{r}"].number_format = DATE
    for col in "IJ":
        ws[f"{col}{r}"].number_format = INR
    ws[f"K{r}"].number_format = INR_SIGNED
    ws[f"L{r}"].number_format = PCT
    ws[f"M{r}"].number_format = "0"
P_LAST = FIRST + len(projects) - 1
add_table(ws, f"A4:O{P_LAST}", "tblPortfolio")
colour_text_rule(ws, f"N{FIRST}:N{P_LAST}", "Red", RED)
colour_text_rule(ws, f"N{FIRST}:N{P_LAST}", "Amber", AMBER)
colour_text_rule(ws, f"N{FIRST}:N{P_LAST}", "Green", GREEN)

# Mini RAG summary
write_headers(ws, 4, 17, ["RAG", "Projects"])
for i, rag in enumerate(["Red", "Amber", "Green"]):
    ws.cell(row=5 + i, column=17, value=rag)
    ws.cell(row=5 + i, column=18, value=f'=COUNTIF($N${FIRST}:$N${P_LAST},Q{5 + i})')
colour_text_rule(ws, "Q5:Q7", "Red", RED)
colour_text_rule(ws, "Q5:Q7", "Amber", AMBER)
colour_text_rule(ws, "Q5:Q7", "Green", GREEN)
ws.freeze_panes = "C5"
set_widths(ws, {"A": 11, "B": 32, "C": 20, "D": 12, "E": 15, "F": 11, "G": 13, "H": 13, "I": 14,
                "J": 14, "K": 14, "L": 11, "M": 10, "N": 9, "O": 26, "P": 3, "Q": 9, "R": 10})

# ===========================================================================
# TAB 4: PO_Recon  (left = one row per PO, right = one row per invoice)
# ===========================================================================
ws = wb.create_sheet("PO_Recon")
title(ws, "PO vs Invoice Reconciliation",
      "Left: SUMIFS adds ALL invoices per PO (partial installments). Right: each invoice checked "
      "for Missing PO (INDEX/MATCH), Duplicate (COUNTIFS) and Overbilled PO.")
HDR = 7
FIRST = 8
PR_LAST = FIRST + len(pos) - 1          # last PO row on this sheet
IC_LAST = FIRST + len(invoices) - 1     # last invoice row on this sheet

# --- KPI block (rows 3-5) ---
kpis = [
    ("A", "B", "Overbilled POs", f'=COUNTIF($K${FIRST}:$K${PR_LAST},"Overbilled")',
     "₹ billed above PO", f'=SUMIFS($I${FIRST}:$I${PR_LAST},$K${FIRST}:$K${PR_LAST},"Overbilled")'),
    ("D", "E", "Duplicate invoices", f'=COUNTIF($V${FIRST}:$V${IC_LAST},"Duplicate")',
     "₹ in duplicates", f'=SUMIFS($R${FIRST}:$R${IC_LAST},$V${FIRST}:$V${IC_LAST},"Duplicate")'),
    ("G", "H", "Missing-PO invoices", f'=COUNTIF($V${FIRST}:$V${IC_LAST},"Missing PO")',
     "₹ without valid PO", f'=SUMIFS($R${FIRST}:$R${IC_LAST},$V${FIRST}:$V${IC_LAST},"Missing PO")'),
]
for lab_col, val_col, lab1, f1, lab2, f2 in kpis:
    ws[f"{lab_col}4"] = lab1
    ws[f"{val_col}4"] = f1
    ws[f"{lab_col}5"] = lab2
    ws[f"{val_col}5"] = f2
    ws[f"{val_col}5"].number_format = INR
    for cell in (f"{lab_col}4", f"{lab_col}5"):
        ws[cell].font = BOLD
    for cell in (f"{val_col}4", f"{val_col}5"):
        ws[cell].fill = KPI_FILL
        ws[cell].font = Font(bold=True, size=12, color="C00000")

# --- LEFT: PO-level reconciliation (A..K) ---
write_headers(ws, HDR, 1, ["PO ID", "Vendor", "Brand", "Channel", "Region", "PO Amount",
                           "Total Invoiced", "No. of Invoices", "Variance", "% Billed", "PO Status"])
for i in range(len(pos)):
    r = FIRST + i
    raw = 2 + i                                   # matching row on Raw_Data
    ws[f"A{r}"] = f"=Raw_Data!A{raw}"
    ws[f"B{r}"] = f"=Raw_Data!C{raw}"
    ws[f"C{r}"] = f"=Raw_Data!D{raw}"
    ws[f"D{r}"] = f"=Raw_Data!E{raw}"
    ws[f"E{r}"] = f"=Raw_Data!F{raw}"
    ws[f"F{r}"] = f"=Raw_Data!I{raw}"
    ws[f"G{r}"] = f"=SUMIFS({R_INV_AMT},{R_INV_PO},A{r})"      # all installments for this PO
    ws[f"H{r}"] = f"=COUNTIFS({R_INV_PO},A{r})"
    ws[f"I{r}"] = f"=G{r}-F{r}"
    ws[f"J{r}"] = f"=IF(F{r}=0,0,G{r}/F{r})"
    ws[f"K{r}"] = f'=IF(H{r}=0,"Not Billed",IF(G{r}>F{r},"Overbilled","OK"))'
    for col in "FG":
        ws[f"{col}{r}"].number_format = INR
    ws[f"I{r}"].number_format = INR_SIGNED
    ws[f"J{r}"].number_format = PCT
add_table(ws, f"A{HDR}:K{PR_LAST}", "tblPORecon")
colour_text_rule(ws, f"K{FIRST}:K{PR_LAST}", "Overbilled", RED)
colour_text_rule(ws, f"K{FIRST}:K{PR_LAST}", "Not Billed", AMBER)

# --- RIGHT: invoice-level checks (N..V) ---
write_headers(ws, HDR, 14, ["Invoice ID", "Invoice PO ID", "Invoice Vendor", "Invoice Date",
                            "Amount", "PO Amount (lookup)", "PO Total Billed",
                            "Occurrence #", "Invoice Flag"])
for i in range(len(invoices)):
    r = FIRST + i
    raw = 2 + i
    ws[f"N{r}"] = f"=Raw_Data!K{raw}"
    ws[f"O{r}"] = f"=Raw_Data!L{raw}"
    ws[f"P{r}"] = f"=Raw_Data!M{raw}"
    ws[f"Q{r}"] = f"=Raw_Data!N{raw}"
    ws[f"R{r}"] = f"=Raw_Data!O{raw}"
    # Look up the PO amount. If the PO does not exist, MATCH errors -> IFERROR shows "NOT FOUND"
    ws[f"S{r}"] = f'=IFERROR(INDEX({R_PO_AMT},MATCH(O{r},{R_PO_ID},0)),"NOT FOUND")'
    ws[f"T{r}"] = f"=SUMIFS({R_INV_AMT},{R_INV_PO},O{r})"
    # Running count: how many times have we seen this invoice_id + vendor + amount SO FAR?
    # 1 = first (genuine) copy, 2+ = duplicate re-submission
    ws[f"U{r}"] = f"=COUNTIFS($N${FIRST}:N{r},N{r},$P${FIRST}:P{r},P{r},$R${FIRST}:R{r},R{r})"
    ws[f"V{r}"] = (f'=IF(S{r}="NOT FOUND","Missing PO",'
                   f'IF(U{r}>1,"Duplicate",IF(T{r}>S{r},"Overbilled","OK")))')
    ws[f"Q{r}"].number_format = DATE
    for col in "RST":
        ws[f"{col}{r}"].number_format = INR
add_table(ws, f"N{HDR}:V{IC_LAST}", "tblInvoiceCheck")
for text, style in [("Missing PO", RED), ("Duplicate", RED), ("Overbilled", AMBER)]:
    colour_text_rule(ws, f"V{FIRST}:V{IC_LAST}", text, style)
ws.freeze_panes = f"A{FIRST}"
set_widths(ws, {"A": 19, "B": 19, "C": 20, "D": 19, "E": 15, "F": 13, "G": 14, "H": 12, "I": 13,
                "J": 10, "K": 12, "L": 3, "M": 3, "N": 12, "O": 13, "P": 19, "Q": 13, "R": 12,
                "S": 18, "T": 15, "U": 12, "V": 13})

# ===========================================================================
# TAB 5: SaaS_Audit
# ===========================================================================
ws = wb.create_sheet("SaaS_Audit")
title(ws, "SaaS Licence Audit - Utilization, Savings & Renewals",
      "Underutilized uses Cover!$C$6. Renewal alert uses Cover!$C$7. Savings are POTENTIAL and simulated.")
headers = ["Licence ID", "Vendor", "Product", "Region", "Seats Paid", "Seats Used", "Annual Cost",
           "Renewal Date", "Utilization %", "Cost per Seat", "Utilization Flag",
           "Potential Savings", "Days to Renewal", "Renewal Alert", "Recommended Action"]
write_headers(ws, 4, 1, headers)
FIRST = 5
for i, row in enumerate(saas.itertuples(index=False)):
    r = FIRST + i
    values = [row.licence_id, row.vendor, row.product, row.region, int(row.seats_paid),
              int(row.seats_used), int(row.annual_cost_inr), to_date(row.renewal_date)]
    for c, v in enumerate(values, start=1):
        ws.cell(row=r, column=c, value=v)
    ws[f"I{r}"] = f"=IF(E{r}=0,0,F{r}/E{r})"
    ws[f"J{r}"] = f"=IF(E{r}=0,0,G{r}/E{r})"
    ws[f"K{r}"] = f'=IF(I{r}<Cover!$C$6,"Underutilized","OK")'
    # Savings = unused seats x cost per seat (only counted when Underutilized)
    ws[f"L{r}"] = f'=IF(K{r}="Underutilized",(E{r}-F{r})*J{r},0)'
    ws[f"M{r}"] = f"=H{r}-TODAY()"
    ws[f"N{r}"] = f'=IF(M{r}<0,"Overdue",IF(M{r}<=Cover!$C$7,"Renew Soon","OK"))'
    ws[f"O{r}"] = (f'=IF(AND(K{r}="Underutilized",N{r}<>"OK"),"Right-size seats BEFORE renewal",'
                   f'IF(K{r}="Underutilized","Plan seat reduction",'
                   f'IF(N{r}<>"OK","Start renewal review","No action")))')
    ws[f"H{r}"].number_format = DATE
    for col in "GJL":
        ws[f"{col}{r}"].number_format = INR
    ws[f"I{r}"].number_format = PCT
    ws[f"M{r}"].number_format = "0"
S_LAST = FIRST + len(saas) - 1
add_table(ws, f"A4:O{S_LAST}", "tblSaaS")
colour_text_rule(ws, f"K{FIRST}:K{S_LAST}", "Underutilized", AMBER)
colour_text_rule(ws, f"N{FIRST}:N{S_LAST}", "Overdue", RED)
colour_text_rule(ws, f"N{FIRST}:N{S_LAST}", "Renew Soon", AMBER)
ws.freeze_panes = "C5"
set_widths(ws, {"A": 11, "B": 12, "C": 30, "D": 15, "E": 11, "F": 11, "G": 15, "H": 13, "I": 12,
                "J": 13, "K": 15, "L": 16, "M": 11, "N": 13, "O": 32})

# ===========================================================================
# TAB 6: Dashboard  (blank canvas - owner adds Pivots / Slicers / charts)
# ===========================================================================
ws = wb.create_sheet("Dashboard")
title(ws, "Governance Dashboard",
      "Build here by hand: KPI cards (row 4), Pivot Tables + charts (from row 8), Region & Channel slicers. "
      "After changing a Cover threshold: Data > Refresh All.")
set_widths(ws, {get_column_letter(c): 14 for c in range(1, 20)})

# ===========================================================================
# TAB 7: Exec_Summary  (3 findings, ₹ impact, 3 actions - all live)
# ===========================================================================
ws = wb.create_sheet("Exec_Summary")
title(ws, "Executive Summary", DISCLAIMER)
ws.merge_cells("A2:F2")
ws["A2"].alignment = WRAP
ws.row_dimensions[2].height = 30

P_RAG = f"Portfolio!$N$5:$N${P_LAST}"
P_VAR = f"Portfolio!$K$5:$K${P_LAST}"
P_DAYS = f"Portfolio!$M$5:$M${P_LAST}"
S_FLAG = f"SaaS_Audit!$K$5:$K${S_LAST}"
S_ALERT = f"SaaS_Audit!$N$5:$N${S_LAST}"
S_SAVE = f"SaaS_Audit!$L$5:$L${S_LAST}"

# Headline KPIs
kpi_labels = ["Red projects", "Billing ₹ at risk", "SaaS savings potential", "SaaS renewals due / overdue"]
kpi_formulas = [
    f'=COUNTIF({P_RAG},"Red")',
    "=PO_Recon!$B$5+PO_Recon!$E$5+PO_Recon!$H$5",
    f"=SUM({S_SAVE})",
    f'=COUNTIF({S_ALERT},"Renew Soon")+COUNTIF({S_ALERT},"Overdue")',
]
for i, (lab, f) in enumerate(zip(kpi_labels, kpi_formulas)):
    col = get_column_letter(2 + i)
    ws[f"{col}4"] = lab
    ws[f"{col}4"].font = BOLD
    ws[f"{col}4"].alignment = Alignment(wrap_text=True)
    ws[f"{col}5"] = f
    ws[f"{col}5"].font = Font(bold=True, size=16, color=NAVY)
    ws[f"{col}5"].fill = KPI_FILL
    if i in (1, 2):
        ws[f"{col}5"].number_format = INR

write_headers(ws, 7, 1, ["#", "Finding (live)", "₹ Impact", "Impact Type", "Recommended Action"])
findings = [
    (
        '=PO_Recon!$B$4&" POs are overbilled, plus "&PO_Recon!$E$4&" duplicate invoices and "'
        '&PO_Recon!$H$4&" invoices with no valid PO are in the payment queue."',
        "=PO_Recon!$B$5+PO_Recon!$E$5+PO_Recon!$H$5",
        "₹ at risk of over-payment",
        "Put flagged invoices on AP hold; enforce 3-way match (PO - goods receipt - invoice) "
        "before payment; recover overbilled amounts from vendors.",
    ),
    (
        f'=COUNTIF({S_FLAG},"Underutilized")&" of "&COUNTA(SaaS_Audit!$A$5:$A${S_LAST})'
        f'&" SaaS licences are below "&TEXT(Cover!$C$6,"0%")&" seat utilization; "'
        f'&(COUNTIF({S_ALERT},"Renew Soon")+COUNTIF({S_ALERT},"Overdue"))'
        f'&" renew within "&Cover!$C$7&" days or are overdue."',
        f"=SUM({S_SAVE})",
        "₹ potential annual savings",
        "Right-size seat counts before each renewal date; run a monthly inactive-user "
        "reclaim with the licence owners.",
    ),
    (
        f'=COUNTIF({P_RAG},"Red")&" of "&COUNTA(Portfolio!$A$5:$A${P_LAST})&" projects are RED ("'
        f'&COUNTIF({P_DAYS},"<0")&" past deadline). Over-budget projects have overspent by the amount shown."',
        f'=SUMIF({P_VAR},">0")',
        "₹ overspend vs budget",
        "Weekly steering review of Red projects; re-baseline scope or budget; "
        "escalate vendor delays to the PMO.",
    ),
]
for i, (finding, impact, impact_type, action) in enumerate(findings):
    r = 8 + i
    ws[f"A{r}"] = i + 1
    ws[f"B{r}"] = finding
    ws[f"C{r}"] = impact
    ws[f"C{r}"].number_format = INR
    ws[f"C{r}"].font = Font(bold=True, color="C00000")
    ws[f"D{r}"] = impact_type
    ws[f"E{r}"] = action
    for col in "ABCDE":
        ws[f"{col}{r}"].alignment = WRAP
    ws.row_dimensions[r].height = 62
ws["A12"] = ("All figures are live formulas linked to Portfolio, PO_Recon, SaaS_Audit and Cover. "
             "Simulated data - illustrative only, not real savings.")
ws["A12"].font = NOTE_FONT
set_widths(ws, {"A": 4, "B": 55, "C": 22, "D": 24, "E": 55, "F": 4})

# ---------------------------------------------------------------------------
# Save. fullCalcOnLoad tells Excel to calculate every formula when opened.
# ---------------------------------------------------------------------------
wb.calculation.fullCalcOnLoad = True
wb.active = 0
wb.save(OUT_FILE)
print("Workbook saved:", OUT_FILE)
