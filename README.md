# Smart Invoice Reconciliation Engine

Automatically matches vendor invoices against purchase orders,
flags mismatches, duplicates, and missing POs,
and generates a formatted Excel reconciliation report.

---

## What It Does

| Problem | How engine handles it |
|---|---|
| Vendor invoiced wrong amount | Flags as AMOUNT MISMATCH with variance ₹ and % |
| Same invoice submitted twice | Detects DUPLICATE — prevents double payment |
| Invoice has no PO number | Tries to match by vendor + amount automatically |
| PO number doesn't exist | Flags as PO NOT FOUND |
| Vendor name spelled differently | Fuzzy matching handles TCS vs Tata Consultancy Services |

---

## Setup — 3 Steps

### Step 1 — Install packages
```bash
pip install pandas openpyxl streamlit
```

### Step 2 — Generate sample data
```bash
python generate_data.py
```
Creates `purchase_orders.xlsx` and `invoices.xlsx` with 80 POs and 88 invoices.

### Step 3 — Run

**Option A — With Streamlit UI (recommended)**
```bash
streamlit run app.py
```
Opens browser at http://localhost:8501

**Option B — Command line (no Streamlit needed)**
```bash
python run_without_streamlit.py
```

**Option C — Your own files**
```bash
python run_without_streamlit.py --po your_po_file.xlsx --inv your_invoices.xlsx
```

---

## Output Report — 4 Sheets

| Sheet | Contents |
|---|---|
| Summary | Executive overview — counts, amounts, status breakdown |
| All Results | Every invoice with match result and action required |
| Exceptions | Only flagged invoices — for the finance team to action |
| Cleared for Payment | Only matched invoices — safe to process |

---

## Project Files

```
invoice_reconciliation/
├── app.py                    ← Streamlit UI
├── reconciliation_engine.py  ← Core matching logic
├── run_without_streamlit.py  ← Command line runner
├── generate_data.py          ← Sample data generator
├── requirements.txt
└── README.md
```

---

## How to Use Your Own Real Data

Your PO Register needs these columns (names don't have to match exactly):
- PO Number
- Vendor Name
- PO Amount
- PO Date (optional)

Your Invoice file needs:
- Invoice Number
- Vendor Name
- Invoice Amount
- PO Reference (can be blank — engine will try to match anyway)
- Invoice Date (optional)

The engine automatically standardises column names.

---

## CV Bullet Points (use these)

- Built an **automated invoice reconciliation engine** in Python that fuzzy-matches vendor invoices to purchase orders, detecting amount mismatches, duplicate submissions, and missing PO references across large transaction datasets
- Implemented **token-based fuzzy vendor name matching** to handle real-world inconsistencies (e.g. "TCS" matched to "Tata Consultancy Services") without any external ML libraries
- Engineered **4-category exception classification** (amount mismatch, duplicate, no PO, missing ref) with actionable commentary per invoice — outputs a formatted 4-sheet Excel report ready for finance team use
- Built a **Streamlit web UI** enabling non-technical finance staff to upload files and download reports without writing any code
