"""
Three-way style reconciliation of vendor invoices against purchase orders.

Checks every invoice for:
  1. Duplicate invoice   - same invoice number, or same PO + quantity + unit price
                           already billed earlier
  2. PO not found        - invoice references a PO number that does not exist
  3. Vendor mismatch     - invoice vendor differs from the PO vendor
  4. Quantity mismatch   - invoiced quantity is higher than the PO quantity
  5. Price mismatch      - invoiced unit price differs from the PO price by more
                           than the tolerance (0.5%)
It also lists POs with no invoice yet (open / unbilled commitments).

Outputs (in output/):
  reconciliation_detail.csv  - every invoice with its status and variance
  exception_report.csv       - only the invoices that need follow-up
  open_pos.csv               - POs not yet invoiced
  check_vs_answer_key.txt    - how the checks compare with the planted issues
  charts/*.png               - summary charts
"""
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker
import pandas as pd

PRICE_TOLERANCE = 0.005  # 0.5%
OUT = Path("output")
(OUT / "charts").mkdir(parents=True, exist_ok=True)

po = pd.read_csv("data/purchase_orders.csv", parse_dates=["PO_Date"])
inv = pd.read_csv("data/invoices.csv", parse_dates=["Invoice_Date"])

# Process invoices in date order so the later copy of a duplicate is the one flagged
inv = inv.sort_values(["Invoice_Date", "Invoice_Number"]).reset_index(drop=True)

df = inv.merge(
    po[["PO_Number", "Vendor_ID", "PO_Qty", "PO_Unit_Price", "PO_Amount"]].rename(
        columns={"Vendor_ID": "PO_Vendor_ID"}),
    on="PO_Number", how="left")

df["Dup_Number"] = df.duplicated("Invoice_Number", keep="first")
df["Dup_Rekeyed"] = df.duplicated(["PO_Number", "Inv_Qty", "Inv_Unit_Price"], keep="first") & ~df["Dup_Number"]
df["PO_Found"] = df["PO_Qty"].notna()
df["Vendor_OK"] = ~df["PO_Found"] | (df["Vendor_ID"] == df["PO_Vendor_ID"])
df["Qty_OK"] = ~df["PO_Found"] | (df["Inv_Qty"] <= df["PO_Qty"])
df["Price_OK"] = ~df["PO_Found"] | (
    (df["Inv_Unit_Price"] - df["PO_Unit_Price"]).abs() <= df["PO_Unit_Price"] * PRICE_TOLERANCE)


def status(r):
    if r.Dup_Number or r.Dup_Rekeyed:
        return "Duplicate invoice"
    if not r.PO_Found:
        return "PO not found"
    if not r.Vendor_OK:
        return "Vendor mismatch"
    if not r.Qty_OK and not r.Price_OK:
        return "Price and quantity mismatch"
    if not r.Qty_OK:
        return "Quantity mismatch"
    if not r.Price_OK:
        return "Price mismatch"
    return "Matched"


df["Status"] = df.apply(status, axis=1)
# Dollar exposure: amount billed above the PO (whole amount if duplicate or no PO)
df["Variance"] = (df["Inv_Amount"] - df["PO_Amount"].fillna(0)).round(2)
df.loc[df["Status"] == "Duplicate invoice", "Variance"] = df["Inv_Amount"]

cols = ["Invoice_Number", "Invoice_Date", "Vendor_ID", "Vendor_Name", "PO_Number", "Item",
        "Inv_Qty", "PO_Qty", "Inv_Unit_Price", "PO_Unit_Price", "Inv_Amount", "PO_Amount",
        "Variance", "Status"]
df[cols].to_csv(OUT / "reconciliation_detail.csv", index=False)
exceptions = df[df["Status"] != "Matched"][cols].sort_values("Variance", ascending=False)
exceptions.to_csv(OUT / "exception_report.csv", index=False)

open_pos = po[~po["PO_Number"].isin(inv["PO_Number"])]
open_pos.to_csv(OUT / "open_pos.csv", index=False)

# ---------------- Summary ----------------
summary = (df.groupby("Status")
             .agg(Invoices=("Invoice_Number", "count"), Dollar_Exposure=("Variance", "sum"))
             .sort_values("Invoices", ascending=False))
print(summary.round(2))
print(f"\nOpen POs (no invoice yet): {len(open_pos)}  totaling ${open_pos['PO_Amount'].sum():,.2f}")

# ---------------- Compare with the planted answer key ----------------
key = pd.read_csv("data/planted_issues.csv")
key_inv = key[key["Planted_Issue"] != "PO not yet invoiced"]
flagged = set(exceptions["Invoice_Number"])
planted_set = set(key_inv["Invoice_Number"])
caught = planted_set & flagged
missed = planted_set - flagged
extra = flagged - planted_set
key_open = set(key.loc[key["Planted_Issue"] == "PO not yet invoiced", "PO_Number"])
with open(OUT / "check_vs_answer_key.txt", "w") as f:
    f.write(f"Planted invoice issues: {len(planted_set)}\n")
    f.write(f"Caught by the checks:   {len(caught)}\n")
    f.write(f"Missed:                 {len(missed)} {sorted(missed)}\n")
    f.write(f"Flagged but not planted:{len(extra)} {sorted(extra)}\n")
    f.write(f"Open POs found: {len(open_pos)} of {len(key_open)} planted\n")
print(open(OUT / "check_vs_answer_key.txt").read())

# ---------------- Charts ----------------
exc = summary.drop(index="Matched", errors="ignore")
fig, ax = plt.subplots(figsize=(7, 3.8))
ax.barh(exc.index[::-1], exc["Invoices"][::-1], color="#3b6ea5")
for y, v in enumerate(exc["Invoices"][::-1]):
    ax.text(v + 0.2, y, str(v), va="center", fontsize=9)
ax.set_xlabel("Invoices")
ax.set_title("Exceptions by type")
ax.spines[["top", "right"]].set_visible(False)
fig.tight_layout()
fig.savefig(OUT / "charts" / "exceptions_by_type.png", dpi=150)

by_vendor = (df[df["Status"] != "Matched"].groupby("Vendor_Name")["Variance"].sum()
             .sort_values())
fig, ax = plt.subplots(figsize=(7, 3.8))
ax.barh(by_vendor.index, by_vendor.values, color="#c0504d")
for y, v in enumerate(by_vendor.values):
    ax.text(v, y, f" ${v:,.0f}", va="center", fontsize=9)
ax.set_xlabel("Dollars billed above PO")
ax.xaxis.set_major_formatter(matplotlib.ticker.FuncFormatter(lambda x, _: f"${x/1000:,.0f}K"))
ax.set_title("Dollar exposure by vendor")
ax.spines[["top", "right"]].set_visible(False)
fig.tight_layout()
fig.savefig(OUT / "charts" / "exposure_by_vendor.png", dpi=150)
