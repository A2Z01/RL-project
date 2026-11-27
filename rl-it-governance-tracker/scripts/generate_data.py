"""
generate_data.py  -  STEP 1 of 3
=================================
Creates a SIMULATED FY2026 IT-governance dataset for a global omni-channel
retail IT team. Not affiliated with Ralph Lauren. Zero real company data.

Output (messy ON PURPOSE) -> data/raw/
    projects.csv          30 IT projects
    purchase_orders.csv  150 purchase orders (POs)
    invoices.csv         200 invoices (some POs are billed in 2 installments)
    saas_licences.csv     20 SaaS licences

We plant TWO kinds of errors:

  A) FORMAT errors  -> fixed by clean_data.py and written to the DQ log
       - blank vendor names on some POs
       - region typos ("Asia Pac", "apac", "EU", "N. America" ...)
       - mixed date formats ("2026-11-03", "03/11/2026", "03-Nov-2026", "Nov 03, 2026")
       - vendor names with wrong casing / trailing spaces on some invoices

  B) BUSINESS errors -> deliberately KEPT in the data.
     Excel formulas on the PO_Recon tab catch them live:
       - 6 duplicate invoices          (same invoice_id + vendor + amount)
       - 8 overbilled POs              (sum of invoices > PO amount)
       - 4 invoices with missing/invalid PO numbers

Run:  python scripts/generate_data.py
"""

import random
from datetime import date, timedelta
from pathlib import Path

import pandas as pd

# ---------------------------------------------------------------------------
# 0. Settings
# ---------------------------------------------------------------------------
SEED = 42                      # same seed -> same data every run
random.seed(SEED)

ROOT = Path(__file__).resolve().parent.parent
RAW_DIR = ROOT / "data" / "raw"
RAW_DIR.mkdir(parents=True, exist_ok=True)

LAST_INVOICE_DATE = date(2026, 11, 25)   # no invoice is dated after this

BRANDS = ["Polo Ralph Lauren", "Lauren Ralph Lauren", "RRL", "Ralph Lauren Home"]
CHANNELS = ["Stores", "E-commerce", "Wholesale"]
REGIONS = ["North America", "Europe", "APAC"]

# Typos we inject for each correct region name
REGION_TYPOS = {
    "APAC": ["Asia Pac", "apac", "APAC ", "Asia-Pacific"],
    "Europe": ["europe", "EU", "Europe "],
    "North America": ["N. America", "north america", "NA"],
}

# IT vendors that raise POs, and what they usually sell
VENDOR_CATEGORY = {
    "Infosys": "Implementation Services",
    "TCS": "Implementation Services",
    "Wipro": "Managed Services",
    "Accenture": "Consulting",
    "Deloitte": "Consulting",
    "Dell Technologies": "Hardware",
    "HP Inc": "Hardware",
    "Zebra Technologies": "Store Hardware",
    "Cisco": "Network",
    "Oracle": "Software",
    "Microsoft": "Software",
    "SAP": "Software",
    "Salesforce": "Software",
    "ServiceNow": "Software",
}


# ---------------------------------------------------------------------------
# 1. Small helper functions
# ---------------------------------------------------------------------------
def random_date(start, end):
    """Random date between start and end (inclusive)."""
    return start + timedelta(days=random.randint(0, (end - start).days))


def messy_date(d, messy_rate=0.15):
    """Return the date as text. ~15% of the time use a non-standard format."""
    if random.random() < messy_rate:
        fmt = random.choice(["%d/%m/%Y", "%d-%b-%Y", "%b %d, %Y"])
    else:
        fmt = "%Y-%m-%d"
    return d.strftime(fmt)


def messy_region(region, typo_rate=0.12):
    """~12% of the time replace the region with a typo."""
    if random.random() < typo_rate:
        return random.choice(REGION_TYPOS[region])
    return region


# ---------------------------------------------------------------------------
# 2. Projects (30)
# ---------------------------------------------------------------------------
PROJECT_NAMES = [
    "POS Upgrade - Flagship Stores", "Endless Aisle Kiosk Rollout",
    "E-commerce Platform Re-platform", "RFID Inventory Tracking",
    "Wholesale EDI Modernization", "Store Wi-Fi Refresh",
    "Clienteling App for Stylists", "Order Management System Upgrade",
    "Data Lake Migration", "SAP S/4HANA Finance Rollout",
    "Mobile POS for Pop-up Stores", "Buy Online Pick-up In Store",
    "Warehouse Scanner Refresh", "Endpoint Detection & Response",
    "Service Desk Consolidation", "Digital Receipts",
    "Loyalty Platform Integration", "Store Network SD-WAN",
    "Product Information Management", "B2B Wholesale Portal",
    "Personalization Engine", "Payment Gateway Upgrade",
    "Store Analytics Dashboard", "Corporate Laptop Refresh",
    "Returns Automation", "Supply Chain Visibility",
    "Contact Center Cloud Migration", "Single Sign-On Rollout",
    "Visual Merchandising App", "Disaster Recovery Upgrade",
]
OWNERS = ["A. Sharma", "J. Miller", "L. Rossi", "K. Tanaka",
          "P. Nair", "S. Dubois", "M. Chen", "R. Iyer"]

projects = []
for i, name in enumerate(PROJECT_NAMES, start=1):
    region = random.choice(REGIONS)
    budget = random.randrange(5_000_000, 40_000_000, 50_000)      # Rs 50 L - 4 Cr

    # How far spend is from budget: most on/under, some slightly over, some badly over
    on_track = random.uniform(-0.20, 0.03)
    slightly_over = random.uniform(0.055, 0.095)
    badly_over = random.uniform(0.11, 0.30)
    over_pct = random.choices([on_track, slightly_over, badly_over], weights=[60, 20, 20])[0]

    start = random_date(date(2026, 1, 5), date(2026, 7, 31))
    deadline = random_date(date(2026, 10, 1), date(2027, 6, 30))   # Oct 2026 - Jun 2027

    projects.append({
        "project_id": f"PRJ-{i:03d}",
        "project_name": name,
        "brand": random.choice(BRANDS),
        "channel": random.choice(CHANNELS),
        "region": region,                       # correct value for now
        "owner": random.choice(OWNERS),
        "start_date": start,
        "deadline": deadline,
        "budget_inr": budget,
        "actual_spend_inr": int(round(budget * (1 + over_pct), -3)),
    })

# ---------------------------------------------------------------------------
# 3. Purchase orders (150)
# ---------------------------------------------------------------------------
pos = []
for n in range(150):
    prj = random.choice(projects)
    vendor = random.choice(list(VENDOR_CATEGORY))
    pos.append({
        "po_id": f"PO-{1001 + n}",
        "project_id": prj["project_id"],
        "vendor": vendor,
        "brand": prj["brand"],
        "channel": prj["channel"],
        "region": prj["region"],
        "category": VENDOR_CATEGORY[vendor],
        "po_date": random_date(date(2026, 4, 1), date(2026, 10, 15)),
        "po_amount_inr": random.randrange(200_000, 4_000_000, 5_000),   # Rs 2 L - 40 L
    })
po_lookup = {p["po_id"]: p for p in pos}

# ---------------------------------------------------------------------------
# 4. Invoices (200) = 190 normal + 4 missing-PO + 6 duplicates
# ---------------------------------------------------------------------------
all_po_ids = [p["po_id"] for p in pos]
billed_pos = random.sample(all_po_ids, 140)            # 10 POs not billed yet
overbilled_pos = set(random.sample(billed_pos, 8))     # BUSINESS ERROR: overbilled
two_installment_pos = set(random.sample(billed_pos, 50))  # partial billing

invoices = []
for po_id in billed_pos:
    po = po_lookup[po_id]
    # Fraction of the PO that has been billed so far
    if po_id in overbilled_pos:
        billed_share = random.uniform(1.06, 1.25)      # more than 100% -> overbilled
    else:
        billed_share = random.uniform(0.35, 0.98)
    total = round(po["po_amount_inr"] * billed_share)

    if po_id in two_installment_pos:
        first = round(total * random.uniform(0.4, 0.6))
        parts = [first, total - first]
    else:
        parts = [total]

    inv_date = po["po_date"]
    for amount in parts:
        inv_date = min(inv_date + timedelta(days=random.randint(10, 60)), LAST_INVOICE_DATE)
        invoices.append({"po_id": po_id, "vendor": po["vendor"],
                         "invoice_date": inv_date, "amount_inr": amount})

# BUSINESS ERROR: 4 invoices whose PO does not exist in the PO table
for bad_po in ["PO-9001", "PO-9002", "PO-0000", "PO-1O15"]:   # PO-1O15 uses a letter O
    invoices.append({
        "po_id": bad_po,
        "vendor": random.choice(list(VENDOR_CATEGORY)),
        "invoice_date": random_date(date(2026, 6, 1), LAST_INVOICE_DATE),
        "amount_inr": random.randrange(100_000, 800_000, 500),
    })

# Give invoice numbers in date order
invoices.sort(key=lambda r: r["invoice_date"])
for k, inv in enumerate(invoices):
    inv["invoice_id"] = f"INV-{50001 + k}"

# BUSINESS ERROR: 6 duplicate invoices (same id, vendor, amount; re-submitted a few days later)
# Only duplicate invoices where the copy does NOT push the PO over its amount,
# so "Duplicate" and "Overbilled" stay two separate, clean findings.
billed_so_far = {}
for inv in invoices:
    billed_so_far[inv["po_id"]] = billed_so_far.get(inv["po_id"], 0) + inv["amount_inr"]

candidates = [inv for inv in invoices
              if inv["po_id"] in po_lookup
              and inv["po_id"] not in overbilled_pos
              and billed_so_far[inv["po_id"]] + inv["amount_inr"] < po_lookup[inv["po_id"]]["po_amount_inr"]]
used_pos = set()
duplicates = []
for inv in random.sample(candidates, len(candidates)):
    if inv["po_id"] in used_pos:
        continue                       # max one duplicate per PO
    copy = dict(inv)
    copy["invoice_date"] = min(inv["invoice_date"] + timedelta(days=random.randint(2, 9)),
                               LAST_INVOICE_DATE)
    duplicates.append(copy)
    used_pos.add(inv["po_id"])
    if len(duplicates) == 6:
        break
invoices += duplicates
invoices.sort(key=lambda r: r["invoice_date"])
assert len(invoices) == 200, len(invoices)

# ---------------------------------------------------------------------------
# 5. SaaS licences (20) - real vendor names, simulated contracts
#    (vendor, product, region, Rs price per seat per year, typical seats)
# ---------------------------------------------------------------------------
SAAS = [
    ("Microsoft", "Microsoft 365 E3", "North America", 32_000, 1500),
    ("Microsoft", "Microsoft 365 E3", "Europe", 32_000, 1000),
    ("Microsoft", "Microsoft 365 F3 (Store staff)", "APAC", 7_000, 2000),
    ("Salesforce", "Sales Cloud", "North America", 150_000, 120),
    ("Salesforce", "Service Cloud", "Europe", 150_000, 90),
    ("Salesforce", "Marketing Cloud", "APAC", 200_000, 40),
    ("SAP", "S/4HANA Professional User", "North America", 250_000, 80),
    ("SAP", "SuccessFactors", "Europe", 60_000, 300),
    ("Zoom", "Zoom Workplace Business", "North America", 18_000, 800),
    ("Zoom", "Zoom Rooms", "Europe", 40_000, 60),
    ("Atlassian", "Jira Software", "APAC", 9_000, 400),
    ("Atlassian", "Confluence", "North America", 6_000, 500),
    ("ServiceNow", "ITSM Fulfiller", "North America", 120_000, 150),
    ("ServiceNow", "HR Service Delivery", "Europe", 80_000, 70),
    ("Adobe", "Creative Cloud All Apps", "North America", 70_000, 200),
    ("Adobe", "Acrobat Pro", "APAC", 20_000, 350),
    ("Adobe", "Experience Manager Sites", "Europe", 300_000, 25),
    ("Slack", "Slack Business+", "North America", 13_000, 900),
    ("Slack", "Slack Business+", "APAC", 13_000, 300),
    ("Slack", "Slack Enterprise Grid", "Europe", 20_000, 600),
]

licences = []
for i, (vendor, product, region, price, seats) in enumerate(SAAS, start=1):
    seats_paid = int(round(seats * random.uniform(0.8, 1.2), -1))
    low_use = random.uniform(0.35, 0.68)
    normal_use = random.uniform(0.72, 0.99)
    utilization = random.choices([low_use, normal_use], weights=[35, 65])[0]
    licences.append({
        "licence_id": f"SAAS-{i:03d}",
        "vendor": vendor,
        "product": product,
        "region": region,
        "seats_paid": seats_paid,
        "seats_used": int(seats_paid * utilization),
        "annual_cost_inr": seats_paid * price,
        "renewal_date": random_date(date(2026, 10, 1), date(2027, 6, 30)),
    })

# ---------------------------------------------------------------------------
# 6. Inject FORMAT errors (fixed later by clean_data.py)
# ---------------------------------------------------------------------------
for p in projects:
    p["region"] = messy_region(p["region"])
    p["start_date"] = messy_date(p["start_date"])
    p["deadline"] = messy_date(p["deadline"])

for po in pos:
    po["region"] = messy_region(po["region"])
    po["po_date"] = messy_date(po["po_date"])

# Blank vendor on 8 billed POs (cleaner can recover it from the invoices)
for po_id in random.sample([p for p in billed_pos if p not in overbilled_pos], 8):
    po_lookup[po_id]["vendor"] = ""

for inv in invoices:
    inv["invoice_date"] = messy_date(inv["invoice_date"])

# Vendor casing / trailing-space problems on 12 invoices
for inv in random.sample(invoices, 12):
    inv["vendor"] = random.choice([inv["vendor"].lower(), inv["vendor"].upper(), inv["vendor"] + " "])

for lic in licences:
    lic["region"] = messy_region(lic["region"], typo_rate=0.2)
    lic["renewal_date"] = messy_date(lic["renewal_date"], messy_rate=0.2)

# ---------------------------------------------------------------------------
# 7. Save CSVs
# ---------------------------------------------------------------------------
pd.DataFrame(projects).to_csv(RAW_DIR / "projects.csv", index=False)
pd.DataFrame(pos).to_csv(RAW_DIR / "purchase_orders.csv", index=False)
inv_cols = ["invoice_id", "po_id", "vendor", "invoice_date", "amount_inr"]
pd.DataFrame(invoices)[inv_cols].to_csv(RAW_DIR / "invoices.csv", index=False)
pd.DataFrame(licences).to_csv(RAW_DIR / "saas_licences.csv", index=False)

print("Raw (messy) data written to", RAW_DIR)
print(f"  projects={len(projects)}  purchase_orders={len(pos)}  "
      f"invoices={len(invoices)}  saas_licences={len(licences)}")
print("  Planted business errors: 6 duplicates, 8 overbilled POs, 4 missing-PO invoices")
