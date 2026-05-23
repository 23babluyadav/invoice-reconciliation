"""
generate_data.py
Generates two realistic messy Excel files:
  - purchase_orders.xlsx   (the PO register — what was approved)
  - invoices.xlsx          (vendor invoices received — messy, real-world)

Run once:  python generate_data.py
"""

import pandas as pd
import random
from datetime import datetime, timedelta
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

random.seed(42)

# ── helpers ────────────────────────────────────────────────
def rand_date(start, days):
    return start + timedelta(days=random.randint(0, days))

def fmt_date(d, style=0):
    styles = ["%d-%m-%Y", "%Y-%m-%d", "%d/%m/%Y", "%B %d, %Y", "%d %b %Y"]
    return d.strftime(styles[style % len(styles)])

def style_sheet(ws, title_row, header_row):
    """Apply clean formatting to a worksheet."""
    ws.row_dimensions[title_row].height = 28
    ws.row_dimensions[header_row].height = 22

    title_cell = ws.cell(row=title_row, column=1)
    title_cell.font = Font(name="Calibri", bold=True, size=13, color="FFFFFF")
    title_cell.fill = PatternFill("solid", fgColor="1F3864")
    title_cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.merge_cells(
        start_row=title_row, start_column=1,
        end_row=title_row, end_column=ws.max_column
    )

    thin = Side(style="thin", color="CCCCCC")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for col in range(1, ws.max_column + 1):
        c = ws.cell(row=header_row, column=col)
        c.font = Font(name="Calibri", bold=True, size=10, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="2E75B6")
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border

    for row in ws.iter_rows(min_row=header_row + 1, max_row=ws.max_row):
        fill = PatternFill("solid", fgColor="EBF5FB" if row[0].row % 2 == 0 else "FFFFFF")
        for cell in row:
            cell.fill = fill
            cell.font = Font(name="Calibri", size=10)
            cell.border = border
            cell.alignment = Alignment(vertical="center")

    for col in ws.columns:
        max_len = max((len(str(c.value or "")) for c in col), default=8)
        ws.column_dimensions[get_column_letter(col[0].column)].width = min(max_len + 4, 35)

# ── VENDOR LIST ────────────────────────────────────────────
vendors = [
    "Tata Consultancy Services",
    "Infosys Limited",
    "Wipro Technologies",
    "HCL Technologies",
    "Tech Mahindra Ltd",
    "Larsen & Toubro",
    "Reliance Industries",
    "Bajaj Auto Limited",
    "Mahindra & Mahindra",
    "Godrej Industries",
]

# Messy vendor name variants (how invoices actually come in)
vendor_variants = {
    "Tata Consultancy Services": ["TCS", "Tata Consultancy Svcs", "TATA CONSULTANCY SERVICES", "Tata Consultancy Services Ltd"],
    "Infosys Limited":           ["Infosys", "INFOSYS LTD", "Infosys Ltd.", "infosys limited"],
    "Wipro Technologies":        ["Wipro", "WIPRO TECH", "Wipro Technologies Ltd", "Wipro Technologies Pvt Ltd"],
    "HCL Technologies":          ["HCL", "HCL Tech", "HCL TECHNOLOGIES LTD", "H C L Technologies"],
    "Tech Mahindra Ltd":         ["Tech Mahindra", "TECH MAHINDRA", "Tech Mahindra Limited", "TechMahindra"],
    "Larsen & Toubro":           ["L&T", "L & T", "LARSEN AND TOUBRO", "Larsen and Toubro Ltd"],
    "Reliance Industries":       ["Reliance", "RELIANCE IND", "Reliance Industries Ltd", "Reliance Ind. Ltd."],
    "Bajaj Auto Limited":        ["Bajaj Auto", "BAJAJ AUTO LTD", "Bajaj Auto Ltd.", "Bajaj"],
    "Mahindra & Mahindra":       ["M&M", "Mahindra", "MAHINDRA AND MAHINDRA", "Mahindra & Mahindra Ltd"],
    "Godrej Industries":         ["Godrej", "GODREJ IND", "Godrej Industries Ltd", "Godrej Inds."],
}

categories = ["IT Services", "Consulting", "Raw Materials", "Logistics",
              "Facility Management", "Marketing", "Legal", "HR Services"]

start = datetime(2024, 1, 1)

# ══════════════════════════════════════════════════════════
# GENERATE PURCHASE ORDERS
# ══════════════════════════════════════════════════════════
po_rows = []
po_ids = []

for i in range(1, 81):
    vendor = random.choice(vendors)
    po_date = rand_date(start, 300)
    amount = round(random.uniform(50000, 2000000), 2)
    po_id = f"PO-2024-{i:04d}"
    po_ids.append((po_id, vendor, po_date, amount))
    po_rows.append({
        "PO Number":       po_id,
        "Vendor Name":     vendor,
        "PO Date":         fmt_date(po_date, 0),
        "Category":        random.choice(categories),
        "PO Amount (₹)":   amount,
        "Department":      random.choice(["Finance", "IT", "Operations", "HR", "Marketing", "Admin"]),
        "Approved By":     random.choice(["Rajesh Kumar", "Priya Sharma", "Anil Mehta", "Sunita Patel"]),
        "Status":          random.choice(["Open", "Open", "Open", "Partially Invoiced", "Closed"]),
        "Description":     f"Services as per agreement - {random.choice(categories)}",
    })

po_df = pd.DataFrame(po_rows)

# ══════════════════════════════════════════════════════════
# GENERATE INVOICES  (messy — real world problems)
# ══════════════════════════════════════════════════════════
inv_rows = []
inv_num = 1000

# Case 1 — Perfect matches (40 invoices)
for po_id, vendor, po_date, amount in random.sample(po_ids, 40):
    inv_date = po_date + timedelta(days=random.randint(3, 30))
    inv_rows.append({
        "Invoice Number":  f"INV-{inv_num}",
        "Vendor Name":     random.choice(vendor_variants[vendor]),   # messy name
        "Invoice Date":    fmt_date(inv_date, random.randint(0, 4)), # messy date format
        "PO Reference":    po_id,
        "Invoice Amount (₹)": amount,                                # exact match
        "Payment Terms":   random.choice(["Net 30", "Net 45", "Net 15", "Immediate"]),
        "GST Number":      f"27ABCDE{random.randint(1000,9999)}F1Z{random.randint(1,9)}",
        "Notes":           "",
    })
    inv_num += 1

# Case 2 — Amount mismatches (15 invoices — vendor billed wrong amount)
for po_id, vendor, po_date, amount in random.sample(po_ids, 15):
    inv_date = po_date + timedelta(days=random.randint(3, 45))
    wrong_amount = round(amount * random.choice([1.05, 1.10, 0.95, 1.15, 0.90]), 2)
    inv_rows.append({
        "Invoice Number":  f"INV-{inv_num}",
        "Vendor Name":     random.choice(vendor_variants[vendor]),
        "Invoice Date":    fmt_date(inv_date, random.randint(0, 4)),
        "PO Reference":    po_id,
        "Invoice Amount (₹)": wrong_amount,
        "Payment Terms":   random.choice(["Net 30", "Net 45"]),
        "GST Number":      f"27ABCDE{random.randint(1000,9999)}F1Z{random.randint(1,9)}",
        "Notes":           "As per revised scope",
    })
    inv_num += 1

# Case 3 — Missing PO reference (10 invoices — vendor forgot to mention PO)
for po_id, vendor, po_date, amount in random.sample(po_ids, 10):
    inv_date = po_date + timedelta(days=random.randint(5, 60))
    inv_rows.append({
        "Invoice Number":  f"INV-{inv_num}",
        "Vendor Name":     random.choice(vendor_variants[vendor]),
        "Invoice Date":    fmt_date(inv_date, random.randint(0, 4)),
        "PO Reference":    "",                                        # missing PO
        "Invoice Amount (₹)": amount,
        "Payment Terms":   "Net 30",
        "GST Number":      f"27ABCDE{random.randint(1000,9999)}F1Z{random.randint(1,9)}",
        "Notes":           "PO reference to be confirmed",
    })
    inv_num += 1

# Case 4 — Duplicate invoices (8 invoices — same invoice sent twice)
dupes = random.sample(po_ids, 8)
for po_id, vendor, po_date, amount in dupes:
    for _ in range(2):
        inv_rows.append({
            "Invoice Number":  f"INV-{inv_num}",         # different number
            "Vendor Name":     vendor_variants[vendor][0],
            "Invoice Date":    fmt_date(po_date + timedelta(days=10), 0),
            "PO Reference":    po_id,
            "Invoice Amount (₹)": amount,                # same amount = duplicate
            "Payment Terms":   "Net 30",
            "GST Number":      f"27ABCDE{random.randint(1000,9999)}F1Z{random.randint(1,9)}",
            "Notes":           "Resubmission" if _ == 1 else "",
        })
        inv_num += 1

# Case 5 — No matching PO (5 invoices — vendor invoiced without a PO)
fake_vendors = random.sample(vendors, 5)
for vendor in fake_vendors:
    inv_rows.append({
        "Invoice Number":  f"INV-{inv_num}",
        "Vendor Name":     random.choice(vendor_variants[vendor]),
        "Invoice Date":    fmt_date(rand_date(start, 300), random.randint(0, 4)),
        "PO Reference":    f"PO-2024-{random.randint(9900, 9999)}",  # fake PO
        "Invoice Amount (₹)": round(random.uniform(50000, 500000), 2),
        "Payment Terms":   "Net 45",
        "GST Number":      f"27ABCDE{random.randint(1000,9999)}F1Z{random.randint(1,9)}",
        "Notes":           "Urgent payment requested",
    })
    inv_num += 1

random.shuffle(inv_rows)
inv_df = pd.DataFrame(inv_rows)

# ══════════════════════════════════════════════════════════
# SAVE TO EXCEL WITH FORMATTING
# ══════════════════════════════════════════════════════════
with pd.ExcelWriter("purchase_orders.xlsx", engine="openpyxl") as writer:
    # title row placeholder
    title_df = pd.DataFrame([[""] * len(po_df.columns)], columns=po_df.columns)
    pd.concat([title_df, po_df], ignore_index=True).to_excel(
        writer, sheet_name="PO Register", index=False
    )
    ws = writer.sheets["PO Register"]
    ws.insert_rows(1)
    ws["A1"] = "PURCHASE ORDER REGISTER — FY 2024-25"
    style_sheet(ws, title_row=1, header_row=2)

with pd.ExcelWriter("invoices.xlsx", engine="openpyxl") as writer:
    title_df = pd.DataFrame([[""] * len(inv_df.columns)], columns=inv_df.columns)
    pd.concat([title_df, inv_df], ignore_index=True).to_excel(
        writer, sheet_name="Invoices", index=False
    )
    ws = writer.sheets["Invoices"]
    ws.insert_rows(1)
    ws["A1"] = "VENDOR INVOICES RECEIVED — FY 2024-25"
    style_sheet(ws, title_row=1, header_row=2)

print("purchase_orders.xlsx created —", len(po_df), "POs")
print("invoices.xlsx created —", len(inv_df), "invoices")
print(f"  Perfect matches: 40")
print(f"  Amount mismatches: 15")
print(f"  Missing PO reference: 10")
print(f"  Duplicate invoices: 16 (8 pairs)")
print(f"  No matching PO: 5")
