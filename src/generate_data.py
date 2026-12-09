"""
Generate synthetic purchase order (PO) and vendor invoice data for a
fictional fiber network construction company.

All data is made up. A fixed random seed makes the output reproducible.
A known set of problems is planted in the invoices so the reconciliation
can be checked against an answer key (data/planted_issues.csv).
"""
import random
from datetime import date, timedelta

import pandas as pd

random.seed(42)

VENDORS = {
    "V101": "Summit Conduit Supply",
    "V102": "Front Range Fiber Co.",
    "V103": "Peak Handhole & Vault",
    "V104": "Mile High Directional Drilling",
    "V105": "Red Rocks Splicing Services",
    "V106": "Platte Valley Traffic Control",
    "V107": "Clear Creek Restoration",
    "V108": "Ridgeline Equipment Rental",
}

# (item, unit, unit price range, typical vendor)
ITEMS = [
    ("1.25in HDPE Conduit", "ft", (0.85, 1.20), "V101"),
    ("2in HDPE Conduit", "ft", (1.40, 1.90), "V101"),
    ("144ct Fiber Cable", "ft", (1.10, 1.60), "V102"),
    ("288ct Fiber Cable", "ft", (1.90, 2.60), "V102"),
    ("Drop Cable 2ct", "ft", (0.22, 0.35), "V102"),
    ("17x30 Handhole", "ea", (210, 290), "V103"),
    ("24x36 Vault", "ea", (480, 650), "V103"),
    ("Directional Bore", "ft", (9.50, 14.00), "V104"),
    ("Fusion Splice", "ea", (18, 28), "V105"),
    ("Splice Closure", "ea", (140, 220), "V105"),
    ("Traffic Control Day", "day", (850, 1250), "V106"),
    ("Sod Restoration", "sqft", (2.10, 3.40), "V107"),
    ("Asphalt Patch", "sqft", (8.00, 12.50), "V107"),
    ("Mini Excavator Rental", "day", (380, 520), "V108"),
]

QTY_RANGE = {"ft": (500, 12000), "ea": (5, 120), "day": (1, 20), "sqft": (100, 3000)}
PROJECTS = ["DEN-North Ring", "Aurora FTTH Ph2", "Lakewood Backbone", "Littleton FTTH Ph1"]

N_PO = 500
start = date(2026, 1, 5)

# ---------------- Purchase orders ----------------
pos = []
for i in range(N_PO):
    item, unit, (lo, hi), vendor = random.choice(ITEMS)
    qty = random.randint(*QTY_RANGE[unit])
    price = round(random.uniform(lo, hi), 2)
    po_date = start + timedelta(days=random.randint(0, 300))
    pos.append({
        "PO_Number": f"PO-{26000 + i}",
        "PO_Date": po_date,
        "Vendor_ID": vendor,
        "Vendor_Name": VENDORS[vendor],
        "Project": random.choice(PROJECTS),
        "Item": item,
        "Unit": unit,
        "PO_Qty": qty,
        "PO_Unit_Price": price,
        "PO_Amount": round(qty * price, 2),
    })
po_df = pd.DataFrame(pos)

# ---------------- Invoices (clean copy of each PO first) ----------------
invoices = []
for n, po in enumerate(pos):
    inv_date = po["PO_Date"] + timedelta(days=random.randint(10, 45))
    invoices.append({
        "Invoice_Number": f"INV-{po['Vendor_ID'][1:]}-{5000 + n}",
        "Invoice_Date": inv_date,
        "Vendor_ID": po["Vendor_ID"],
        "Vendor_Name": po["Vendor_Name"],
        "PO_Number": po["PO_Number"],
        "Item": po["Item"],
        "Inv_Qty": po["PO_Qty"],
        "Inv_Unit_Price": po["PO_Unit_Price"],
    })

planted = []  # answer key


def plant(idx, issue, note):
    planted.append({"Invoice_Number": invoices[idx]["Invoice_Number"], "Planted_Issue": issue, "Note": note})


idxs = random.sample(range(N_PO), 70)
price_idx, qty_idx, vendor_idx, missing_po_idx, no_invoice_idx = (
    idxs[0:18], idxs[18:34], idxs[34:40], idxs[40:52], idxs[52:70])

# Price mismatch: vendor billed a higher unit price than the PO
for i in price_idx:
    bump = random.choice([1.03, 1.05, 1.08, 1.12, 1.20])
    invoices[i]["Inv_Unit_Price"] = round(invoices[i]["Inv_Unit_Price"] * bump, 2)
    plant(i, "Price mismatch", f"unit price raised {round((bump-1)*100)}%")

# Quantity mismatch: billed more than ordered
for i in qty_idx:
    extra = random.choice([1.05, 1.10, 1.25, 1.50])
    old = invoices[i]["Inv_Qty"]
    invoices[i]["Inv_Qty"] = max(int(round(old * extra)), old + 1)  # always at least 1 more
    plant(i, "Quantity mismatch", f"quantity raised {round((extra-1)*100)}%")

# Vendor mismatch: invoice from a different vendor than the PO
for i in vendor_idx:
    other = random.choice([v for v in VENDORS if v != invoices[i]["Vendor_ID"]])
    invoices[i]["Vendor_ID"] = other
    invoices[i]["Vendor_Name"] = VENDORS[other]
    plant(i, "Vendor mismatch", "billed by a vendor not on the PO")

# Missing PO: invoice references a PO number that does not exist
for i in missing_po_idx:
    invoices[i]["PO_Number"] = f"PO-{29000 + i}"
    plant(i, "PO not found", "PO number does not exist")

# Remove some invoices entirely -> POs with no invoice yet (open/unbilled)
removed = {invoices[i]["Invoice_Number"] for i in no_invoice_idx}
invoices = [inv for inv in invoices if inv["Invoice_Number"] not in removed]
planted = [p for p in planted if p["Invoice_Number"] not in removed]

# Duplicates: same invoice submitted twice (exact) or re-keyed with a suffix
dup_sources = random.sample(range(len(invoices)), 10)
for k, i in enumerate(dup_sources):
    dup = dict(invoices[i])
    if k % 2 == 0:
        note = "exact duplicate (same invoice number)"
    else:
        dup["Invoice_Number"] = dup["Invoice_Number"] + "-A"
        note = "re-keyed duplicate (same PO, qty, price; number has suffix)"
    dup["Invoice_Date"] = dup["Invoice_Date"] + timedelta(days=random.randint(3, 20))
    invoices.append(dup)
    planted.append({"Invoice_Number": dup["Invoice_Number"], "Planted_Issue": "Duplicate invoice", "Note": note})

inv_df = pd.DataFrame(invoices).sample(frac=1, random_state=7).reset_index(drop=True)
inv_df["Inv_Amount"] = (inv_df["Inv_Qty"] * inv_df["Inv_Unit_Price"]).round(2)

open_pos = po_df[~po_df["PO_Number"].isin(inv_df["PO_Number"])]["PO_Number"]
for p in open_pos:
    planted.append({"Invoice_Number": "", "PO_Number": p, "Planted_Issue": "PO not yet invoiced", "Note": "no invoice received"})

po_df.to_csv("data/purchase_orders.csv", index=False)
inv_df.to_csv("data/invoices.csv", index=False)
pd.DataFrame(planted).to_csv("data/planted_issues.csv", index=False)

print(f"POs: {len(po_df)}  Invoices: {len(inv_df)}  Planted issues: {len(planted)}")
print(pd.DataFrame(planted)["Planted_Issue"].value_counts())
