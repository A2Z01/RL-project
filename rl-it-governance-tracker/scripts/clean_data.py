"""
clean_data.py  -  STEP 2 of 3
==============================
Fixes FORMAT errors only, and logs every single fix.

    data/raw/*.csv  ->  data/clean/*.csv  +  data/clean/dq_log.csv

What we FIX (format errors):
    1. Region typos          "apac", "Asia Pac", "EU", "NA" ...  -> APAC / Europe / North America
    2. Mixed date formats    "03/11/2026", "03-Nov-2026" ...      -> 2026-11-03 (ISO)
    3. Vendor name casing    "infosys", "TCS " ...                -> Infosys, TCS
    4. Blank PO vendors      ""                                   -> vendor found on that PO's invoices

What we DELIBERATELY DO NOT FIX (business errors):
    - duplicate invoices, overbilled POs, invoices with missing POs
    These stay in the data so the Excel formulas in PO_Recon can catch them live.
    If Python removed them, Excel would have nothing to find.

Run:  python scripts/clean_data.py
"""

from datetime import datetime
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parent.parent
RAW_DIR = ROOT / "data" / "raw"
CLEAN_DIR = ROOT / "data" / "clean"
CLEAN_DIR.mkdir(parents=True, exist_ok=True)

# Every known spelling (lower-case, trimmed) -> the one correct name
REGION_MAP = {
    "north america": "North America", "n. america": "North America", "na": "North America",
    "europe": "Europe", "eu": "Europe",
    "apac": "APAC", "asia pac": "APAC", "asia-pacific": "APAC",
}

# Date formats we accept. Slash dates are day-first (Indian / European style).
DATE_FORMATS = ["%Y-%m-%d", "%d/%m/%Y", "%d-%b-%Y", "%b %d, %Y"]

dq_log = []   # one dict per fix


def log_fix(table, record_id, column, issue_type, original, cleaned):
    """Add one row to the data-quality log."""
    dq_log.append({
        "log_id": f"DQ-{len(dq_log) + 1:03d}",
        "table": table,
        "record_id": record_id,
        "column": column,
        "issue_type": issue_type,
        "original_value": original,
        "cleaned_value": cleaned,
    })


def parse_date(text):
    """Try each known format until one works."""
    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(text.strip(), fmt)
        except ValueError:
            pass
    raise ValueError(f"Unknown date format: {text!r}")


def fix_regions(df, table, id_col):
    for idx, value in df["region"].items():
        correct = REGION_MAP.get(value.strip().lower())
        if correct is None:
            raise ValueError(f"{table}: unknown region {value!r} - add it to REGION_MAP")
        if correct != value:
            log_fix(table, df.at[idx, id_col], "region", "Region typo", value, correct)
            df.at[idx, "region"] = correct


def fix_dates(df, table, id_col, col):
    for idx, value in df[col].items():
        iso = parse_date(value).strftime("%Y-%m-%d")
        if iso != value:
            log_fix(table, df.at[idx, id_col], col, "Mixed date format", value, iso)
            df.at[idx, col] = iso


# ---------------------------------------------------------------------------
# Load raw files as TEXT (so nothing is silently converted, e.g. "NA" -> blank)
# ---------------------------------------------------------------------------
def load(name):
    return pd.read_csv(RAW_DIR / name, dtype=str, keep_default_na=False)


projects = load("projects.csv")
pos = load("purchase_orders.csv")
invoices = load("invoices.csv")
saas = load("saas_licences.csv")

# 1) Regions
fix_regions(projects, "projects", "project_id")
fix_regions(pos, "purchase_orders", "po_id")
fix_regions(saas, "saas_licences", "licence_id")

# 2) Dates
fix_dates(projects, "projects", "project_id", "start_date")
fix_dates(projects, "projects", "project_id", "deadline")
fix_dates(pos, "purchase_orders", "po_id", "po_date")
fix_dates(invoices, "invoices", "invoice_id", "invoice_date")
fix_dates(saas, "saas_licences", "licence_id", "renewal_date")

# 3) Vendor casing on invoices -> match the vendor master (non-blank PO vendors)
vendor_master = {v.lower(): v for v in pos["vendor"] if v.strip()}
for idx, value in invoices["vendor"].items():
    correct = vendor_master.get(value.strip().lower(), value.strip())
    if correct != value:
        log_fix("invoices", invoices.at[idx, "invoice_id"], "vendor",
                "Vendor name casing/spaces", value, correct)
        invoices.at[idx, "vendor"] = correct

# 4) Blank PO vendors -> recover from that PO's invoices
for idx, value in pos["vendor"].items():
    if value.strip() == "":
        po_id = pos.at[idx, "po_id"]
        found = invoices.loc[invoices["po_id"] == po_id, "vendor"]
        fixed = found.mode().iloc[0] if len(found) else "UNKNOWN - REVIEW"
        log_fix("purchase_orders", po_id, "vendor", "Blank vendor", "(blank)", fixed)
        pos.at[idx, "vendor"] = fixed

# ---------------------------------------------------------------------------
# Save
# ---------------------------------------------------------------------------
projects.to_csv(CLEAN_DIR / "projects.csv", index=False)
pos.to_csv(CLEAN_DIR / "purchase_orders.csv", index=False)
invoices.to_csv(CLEAN_DIR / "invoices.csv", index=False)
saas.to_csv(CLEAN_DIR / "saas_licences.csv", index=False)
dq = pd.DataFrame(dq_log)
dq.to_csv(CLEAN_DIR / "dq_log.csv", index=False)

print("Clean data written to", CLEAN_DIR)
print(f"  {len(dq)} format fixes logged:")
print(dq["issue_type"].value_counts().to_string())
print("  Business errors (duplicates / overbilling / missing POs) left in on purpose.")
