"""
Build the Excel version of the reconciliation with live formulas, so the
checks recalculate if any invoice or PO value is edited.
"""
import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

po = pd.read_csv("data/purchase_orders.csv")
inv = pd.read_csv("data/invoices.csv").sort_values(["Invoice_Date", "Invoice_Number"]).reset_index(drop=True)
n_po, n_inv = len(po), len(inv)
last_po, last_inv = n_po + 1, n_inv + 1

FONT = "Arial"
HDR_FILL = PatternFill("solid", fgColor="1F3864")
HDR_FONT = Font(name=FONT, bold=True, color="FFFFFF")
BODY = Font(name=FONT, size=10)
CALC_FILL = PatternFill("solid", fgColor="EEF3FA")      # formula columns
INPUT_FILL = PatternFill("solid", fgColor="FFFF00")     # editable assumption
EXC_FILL = PatternFill("solid", fgColor="F8D7DA")
thin = Side(style="thin", color="BFBFBF")

wb = Workbook()

# ---------------- About ----------------
ab = wb.active
ab.title = "About"
about = [
    ("Invoice-to-PO Reconciliation", None),
    ("All company names, POs and invoices in this workbook are fictional and generated for a portfolio project.", None),
    ("", None),
    ("What this workbook does", None),
    ("Matches 492 vendor invoices to 500 purchase orders for a fictional fiber construction company and flags anything that should not be paid as billed.", None),
    ("", None),
    ("Checks (applied in this order on the Invoices sheet)", None),
    ("1. Duplicate invoice", "Same invoice number seen earlier, or same PO + quantity + unit price already billed (re-keyed duplicate)."),
    ("2. PO not found", "The PO number on the invoice does not exist."),
    ("3. Vendor mismatch", "The invoice comes from a different vendor than the PO."),
    ("4. Quantity mismatch", "Invoiced quantity is higher than the PO quantity."),
    ("5. Price mismatch", "Invoiced unit price differs from the PO price by more than the tolerance on the Summary sheet."),
    ("", None),
    ("Sheets", None),
    ("Summary", "Exception counts and dollars by type, open POs, chart. Price tolerance input is here."),
    ("Invoices", "Raw invoice data (white columns) and the check formulas (shaded blue columns). Exceptions are highlighted red."),
    ("POs", "Raw PO data and whether each PO has been invoiced yet."),
    ("", None),
    ("Legend", None),
    ("Yellow cell", "Input you can change (price tolerance)."),
    ("Blue-shaded column", "Formula - do not overwrite."),
    ("Red row highlight", "Invoice needs follow-up before payment."),
]
for r, (a, b) in enumerate(about, start=1):
    ab.cell(r, 1, a).font = BODY
    if b:
        ab.cell(r, 2, b).font = BODY
ab["A1"].font = Font(name=FONT, size=16, bold=True)
ab["A2"].font = Font(name=FONT, size=9, italic=True, color="666666")
for r in (4, 7, 14, 19):
    ab.cell(r, 1).font = Font(name=FONT, bold=True, size=11)
ab["B20"].fill = INPUT_FILL
ab["B21"].fill = CALC_FILL
ab["B22"].fill = EXC_FILL
ab.column_dimensions["A"].width = 30
ab.column_dimensions["B"].width = 100

# ---------------- POs ----------------
ps = wb.create_sheet("POs")
po_hdr = ["PO_Number", "PO_Date", "Vendor_ID", "Vendor_Name", "Project", "Item", "Unit",
          "PO_Qty", "PO_Unit_Price", "PO_Amount", "Invoices_Received", "PO_Status"]
ps.append(po_hdr)
for i, r in po.iterrows():
    row = i + 2
    ps.append([r.PO_Number, pd.to_datetime(r.PO_Date).date(), r.Vendor_ID, r.Vendor_Name, r.Project,
               r.Item, r.Unit, int(r.PO_Qty), float(r.PO_Unit_Price),
               f"=ROUND(H{row}*I{row},2)",
               f"=COUNTIF(Invoices!$E$2:$E${last_inv},A{row})",
               f'=IF(K{row}=0,"Open - not invoiced","Invoiced")'])

# ---------------- Invoices ----------------
iv = wb.create_sheet("Invoices")
inv_hdr = ["Invoice_Number", "Invoice_Date", "Vendor_ID", "Vendor_Name", "PO_Number", "Item",
           "Inv_Qty", "Inv_Unit_Price", "Inv_Amount",
           "PO_Vendor_ID", "PO_Qty", "PO_Unit_Price", "PO_Amount", "Duplicate?", "Status", "Variance"]
iv.append(inv_hdr)
P = f"POs!$A$2:$A${last_po}"
TOL = "Summary!$C$4"
for i, r in inv.iterrows():
    row = i + 2
    look = lambda col: f'IFERROR(INDEX(POs!${col}$2:${col}${last_po},MATCH(E{row},{P},0)),"")'
    iv.append([
        r.Invoice_Number, pd.to_datetime(r.Invoice_Date).date(), r.Vendor_ID, r.Vendor_Name,
        r.PO_Number, r.Item, int(r.Inv_Qty), float(r.Inv_Unit_Price),
        f"=ROUND(G{row}*H{row},2)",
        "=" + look("C"), "=" + look("H"), "=" + look("I"), "=" + look("J"),
        f'=IF(OR(COUNTIF($A$2:A{row},A{row})>1,COUNTIFS($E$2:E{row},E{row},$G$2:G{row},G{row},$H$2:H{row},H{row})>1),"Yes","No")',
        f'=IF(N{row}="Yes","Duplicate invoice",IF(K{row}="","PO not found",IF(C{row}<>J{row},"Vendor mismatch",'
        f'IF(AND(G{row}>K{row},ABS(H{row}-L{row})>L{row}*{TOL}),"Price and quantity mismatch",'
        f'IF(G{row}>K{row},"Quantity mismatch",IF(ABS(H{row}-L{row})>L{row}*{TOL},"Price mismatch","Matched"))))))',
        f'=IF(O{row}="Duplicate invoice",I{row},ROUND(I{row}-IF(M{row}="",0,M{row}),2))',
    ])

# ---------------- Summary ----------------
sm = wb.create_sheet("Summary", 1)
sm["B2"] = "Reconciliation Summary"
sm["B2"].font = Font(name=FONT, size=14, bold=True)
sm["B4"] = "Price tolerance"
sm["C4"] = 0.005
sm["C4"].fill = INPUT_FILL
sm["C4"].number_format = "0.0%"
sm["D4"] = "Input: allowed difference between invoice and PO unit price"
sm["D4"].font = Font(name=FONT, size=9, italic=True, color="666666")

sm["B6"], sm["C6"], sm["D6"], sm["E6"] = "Status", "Invoices", "% of invoices", "Dollars billed above PO"
statuses = ["Matched", "Duplicate invoice", "PO not found", "Vendor mismatch",
            "Quantity mismatch", "Price mismatch", "Price and quantity mismatch"]
STATUS_RNG = f"Invoices!$O$2:$O${last_inv}"
VAR_RNG = f"Invoices!$P$2:$P${last_inv}"
for k, s in enumerate(statuses):
    r = 7 + k
    sm.cell(r, 2, s)
    sm.cell(r, 3, f"=COUNTIF({STATUS_RNG},B{r})")
    sm.cell(r, 4, f"=IF($C$14=0,0,C{r}/$C$14)")
    sm.cell(r, 5, f"=SUMIF({STATUS_RNG},B{r},{VAR_RNG})")
sm["B14"] = "Total"
sm["C14"] = "=SUM(C7:C13)"
sm["D14"] = "=SUM(D7:D13)"
sm["E14"] = "=SUM(E7:E13)"
sm["B16"] = "Invoices needing follow-up"
sm["C16"] = "=C14-C7"
sm["E16"] = "=E14-E7"
sm["B18"] = "Open POs (not yet invoiced)"
sm["C18"] = f'=COUNTIF(POs!$L$2:$L${last_po},"Open - not invoiced")'
sm["E18"] = f'=SUMIF(POs!$L$2:$L${last_po},"Open - not invoiced",POs!$J$2:$J${last_po})'
sm["F18"] = "PO dollars committed but not yet billed"
sm["F18"].font = Font(name=FONT, size=9, italic=True, color="666666")

for c in "BCDE":
    sm[f"{c}6"].font = HDR_FONT
    sm[f"{c}6"].fill = HDR_FILL
for r in range(7, 19):
    for c in "BCDE":
        cell = sm[f"{c}{r}"]
        if cell.font != HDR_FONT:
            cell.font = Font(name=FONT, size=10, bold=r in (14, 16, 18))
    sm[f"D{r}"].number_format = "0.0%;(0.0%);-"
    sm[f"E{r}"].number_format = '$#,##0;($#,##0);-'
for c in "BCDE":
    sm[f"{c}14"].border = Border(top=thin)
sm.column_dimensions["A"].width = 3
sm.column_dimensions["B"].width = 30
sm.column_dimensions["C"].width = 12
sm.column_dimensions["D"].width = 15
sm.column_dimensions["E"].width = 25
sm.column_dimensions["F"].width = 40

chart = BarChart()
chart.type = "bar"
chart.title = "Exceptions by type"
chart.y_axis.title = "Invoices"
chart.add_data(Reference(sm, min_col=3, min_row=6, max_row=13), titles_from_data=True)
chart.set_categories(Reference(sm, min_col=2, min_row=8, max_row=13))
chart.series[0].val.numRef.f = "Summary!$C$8:$C$13"
chart.legend = None
chart.roundedCorners = False
chart.title.overlay = False
chart.y_axis.title.overlay = False
chart.x_axis.delete = False
chart.y_axis.delete = False
chart.height, chart.width = 8, 16
sm.add_chart(chart, "B21")

# ---------------- Formatting for data sheets ----------------
def style_sheet(ws, n_rows, calc_cols, money_cols, price_cols, date_cols, widths):
    for c in range(1, ws.max_column + 1):
        h = ws.cell(1, c)
        h.font, h.fill = HDR_FONT, HDR_FILL
        h.alignment = Alignment(horizontal="center", wrap_text=True)
    for row in ws.iter_rows(min_row=2, max_row=n_rows + 1):
        for cell in row:
            cell.font = BODY
            col = cell.column_letter
            if col in calc_cols:
                cell.fill = CALC_FILL
            if col in money_cols:
                cell.number_format = '$#,##0.00;($#,##0.00);-'
            if col in price_cols:
                cell.number_format = '$#,##0.00'
            if col in date_cols:
                cell.number_format = "yyyy-mm-dd"
    for col, w in widths.items():
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "B2"
    ws.auto_filter.ref = f"A1:{get_column_letter(ws.max_column)}{n_rows + 1}"


style_sheet(ps, n_po, set("JKL"), set("J"), set("I"), set("B"),
            dict(A=12, B=11, C=9, D=30, E=19, F=22, G=6, H=9, I=12, J=13, K=11, L=19))
style_sheet(iv, n_inv, set("IJKLMNOP"), set("IMP"), set("HL"), set("B"),
            dict(A=16, B=11, C=9, D=30, E=12, F=22, G=9, H=12, I=13, J=11, K=9, L=12, M=13, N=10, O=25, P=13))
for ws in (ps, iv):
    for c in "KLMN" if ws is iv else "H":
        for r in range(2, ws.max_row + 1):
            ws[f"{c}{r}"].number_format = ws[f"{c}{r}"].number_format if c not in "KH" else "#,##0"
for r in range(2, last_inv + 1):
    iv[f"G{r}"].number_format = "#,##0"

iv.conditional_formatting.add(
    f"A2:P{last_inv}",
    FormulaRule(formula=[f'$O2<>"Matched"'], fill=EXC_FILL))
ps.conditional_formatting.add(
    f"A2:L{last_po}",
    FormulaRule(formula=[f'$L2="Open - not invoiced"'], fill=PatternFill("solid", fgColor="FFF2CC")))

wb.save("Invoice_PO_Reconciliation.xlsx")
print("saved")
