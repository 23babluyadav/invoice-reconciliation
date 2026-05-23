"""
reconciliation_engine.py
Core logic for the Smart Invoice Reconciliation Engine.

Handles:
  1. Data loading and cleaning
  2. Fuzzy vendor name matching
  3. Amount tolerance matching
  4. Duplicate detection
  5. Missing PO detection
  6. Generating a fully formatted reconciliation report
"""

import pandas as pd
import re
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, numbers
)
from openpyxl.utils import get_column_letter

# ── FUZZY COLUMN NAME RESOLVER ────────────────────────────
_COLUMN_ALIASES = {
    "po_number":       ["pono", "ponumber", "purchaseorderno", "purchaseorderid", "poid", "poref", "po_no", "po_num"],
    "invoice_number":  ["invoiceno", "invoiceid", "billno", "invno", "inv_no", "invoice_no"],
    "vendor_name":     ["vendor", "vendorname", "supplier", "suppliername", "vendordesc", "party", "partyname"],
    "po_amount":       ["poamount", "povalue", "amount", "totalamount", "grossamount", "netamount", "value"],
    "invoice_amount":  ["invoiceamount", "invoicevalue", "amount", "totalamount", "grossamount", "netamount", "billamount"],
    "po_reference":    ["poreference", "poref", "ponumber", "pono", "referenceno", "ref"],
    "po_date":         ["podate", "date", "orderdate", "documentdate", "createddate"],
    "invoice_date":    ["invoicedate", "date", "billdate", "documentdate", "invdate"],
}

def _normalize(s):
    return re.sub(r"[^a-z0-9]", "", str(s).lower().strip())

def _resolve_columns(df_columns, standard_cols):
    """
    For each standard column name, find the best matching actual column.
    Returns a dict: {standard_name: actual_column_name}
    """
    norm_map = {_normalize(c): c for c in df_columns}  # normalized → original
    resolved = {}
    for std_col in standard_cols:
        aliases = _COLUMN_ALIASES.get(std_col, [])
        # First try exact match on normalized column
        if _normalize(std_col) in norm_map:
            resolved[std_col] = norm_map[_normalize(std_col)]
            continue
        # Then try aliases
        for alias in aliases:
            if alias in norm_map:
                resolved[std_col] = norm_map[alias]
                break
    return resolved

def _safe_get(df, col_map, std_col, default=None):
    """Safely get a column using resolved mapping."""
    actual = col_map.get(std_col)
    if actual and actual in df.columns:
        return df[actual]
    if default is not None:
        return pd.Series([default] * len(df))
    return pd.Series([None] * len(df))

# ── FUZZY MATCH WITHOUT RAPIDFUZZ ─────────────────────────
# Simple but effective token-based similarity
def _tokenize(s):
    s = str(s).lower()
    s = re.sub(r"[^a-z0-9\s]", " ", s)
    s = re.sub(r"\b(ltd|limited|pvt|private|inc|technologies|services|"
               r"industries|auto|consultancy|tech|svcs|inds|and)\b", " ", s)
    return set(s.split())

def fuzzy_similarity(a, b):
    """Token-based Jaccard similarity — works without any external library."""
    ta, tb = _tokenize(a), _tokenize(b)
    if not ta or not tb:
        return 0.0
    intersection = ta & tb
    union = ta | tb
    return len(intersection) / len(union)

def best_vendor_match(inv_vendor, po_vendors, threshold=0.25):
    """
    Find the best matching vendor name from PO list.
    Returns (matched_vendor, score) or (None, 0) if no match.
    """
    best, best_score = None, 0.0
    for v in po_vendors:
        score = fuzzy_similarity(inv_vendor, v)
        if score > best_score:
            best_score = score
            best = v
    if best_score >= threshold:
        return best, round(best_score, 3)
    return None, 0.0

# ── DATE PARSING ───────────────────────────────────────────
def parse_date(val):
    """Parse any common date format into a datetime object."""
    if pd.isna(val) or str(val).strip() == "":
        return None
    val = str(val).strip()
    formats = [
        "%d-%m-%Y", "%Y-%m-%d", "%d/%m/%Y",
        "%B %d, %Y", "%d %b %Y", "%d %B %Y",
        "%m/%d/%Y", "%Y/%m/%d",
    ]
    for fmt in formats:
        try:
            return datetime.strptime(val, fmt)
        except ValueError:
            continue
    return None

# ── AMOUNT CLEANING ────────────────────────────────────────
def clean_amount(val):
    """Strip currency symbols and commas, return float."""
    try:
        cleaned = re.sub(r"[₹$,\s]", "", str(val))
        cleaned = re.sub(r"\((.+)\)", r"-\1", cleaned)
        return float(cleaned)
    except (ValueError, TypeError):
        return 0.0

# ══════════════════════════════════════════════════════════
# MAIN ENGINE CLASS
# ══════════════════════════════════════════════════════════
class ReconciliationEngine:

    def __init__(self, amount_tolerance_pct=2.0):
        """
        amount_tolerance_pct: how much % difference is acceptable
                              before flagging as an amount mismatch.
                              Default = 2% (e.g. rounding differences OK)
        """
        self.tolerance = amount_tolerance_pct / 100.0
        self.po_df = None
        self.inv_df = None
        self.results = None

    # ── STEP 1: LOAD DATA ──────────────────────────────────
    def load_po(self, filepath):
        """Load and clean the PO register."""
        try:
            df = pd.read_excel(filepath, header=1)  # row 2 is header (row 1 is title)
        except Exception:
            df = pd.read_excel(filepath)

        df = df.dropna(how="all")

        # Resolve column names using fuzzy matching
        col_map = _resolve_columns(df.columns, ["po_number", "vendor_name", "po_amount", "po_date"])
        print(f"  PO column mapping: {col_map}")

        # Check required columns
        missing = [c for c in ["po_number", "vendor_name", "po_amount"] if c not in col_map]
        if missing:
            raise ValueError(
                f"Could not find these required columns in PO file: {missing}\n"
                f"Available columns: {list(df.columns)}"
            )

        # Rename to standard names
        rename = {v: k for k, v in col_map.items()}
        df = df.rename(columns=rename)

        df = df[df["po_number"].notna()]

        # Standardise
        df["po_number"]   = df["po_number"].astype(str).str.strip()
        df["vendor_name"] = df["vendor_name"].astype(str).str.strip()
        df["po_amount"]   = df["po_amount"].apply(clean_amount)
        df["po_date"]     = df.get("po_date", pd.Series()).apply(parse_date)

        self.po_df = df
        print(f"  PO file loaded: {len(df)} purchase orders")
        return len(df)

    def load_invoices(self, filepath):
        """Load and clean the invoice file."""
        try:
            df = pd.read_excel(filepath, header=1)
        except Exception:
            df = pd.read_excel(filepath)

        df = df.dropna(how="all")

        # Resolve column names using fuzzy matching
        col_map = _resolve_columns(df.columns, ["invoice_number", "vendor_name", "invoice_amount", "po_reference", "invoice_date"])
        print(f"  Invoice column mapping: {col_map}")

        # Check required columns
        missing = [c for c in ["invoice_number", "vendor_name", "invoice_amount"] if c not in col_map]
        if missing:
            raise ValueError(
                f"Could not find these required columns in Invoice file: {missing}\n"
                f"Available columns: {list(df.columns)}"
            )

        # Rename to standard names
        rename = {v: k for k, v in col_map.items()}
        df = df.rename(columns=rename)

        df = df[df["invoice_number"].notna()]

        df["invoice_number"]  = df["invoice_number"].astype(str).str.strip()
        df["vendor_name"]     = df["vendor_name"].astype(str).str.strip()
        df["invoice_amount"]  = df["invoice_amount"].apply(clean_amount)
        df["po_reference"]    = df.get("po_reference", pd.Series("")).fillna("").astype(str).str.strip()
        df["invoice_date"]    = df.get("invoice_date", pd.Series()).apply(parse_date)

        self.inv_df = df
        print(f"  Invoice file loaded: {len(df)} invoices")
        return len(df)

    # ── STEP 2: RUN RECONCILIATION ─────────────────────────
    def reconcile(self):
        """
        Core matching logic.
        For each invoice, try to find its PO and classify the result.
        """
        if self.po_df is None or self.inv_df is None:
            raise ValueError("Load both files before running reconciliation.")

        po_vendors  = self.po_df["vendor_name"].unique().tolist()
        po_lookup   = {row["po_number"]: row for _, row in self.po_df.iterrows()}
        results     = []

        # Track which invoices we've seen to detect duplicates
        seen_signatures = {}   # key = (matched_po, amount) → invoice_number

        for _, inv in self.inv_df.iterrows():
            inv_no     = inv["invoice_number"]
            inv_vendor = inv["vendor_name"]
            inv_amount = inv["invoice_amount"]
            inv_po_ref = inv["po_reference"]
            inv_date   = inv["invoice_date"]

            result = {
                "Invoice Number":      inv_no,
                "Invoice Vendor":      inv_vendor,
                "Invoice Date":        inv_date.strftime("%d-%b-%Y") if inv_date else "—",
                "Invoice Amount (₹)":  inv_amount,
                "PO Reference":        inv_po_ref if inv_po_ref else "—",
                "Matched PO Number":   "",
                "PO Vendor":           "",
                "PO Amount (₹)":       "",
                "Amount Variance (₹)": "",
                "Variance %":          "",
                "Vendor Match Score":  "",
                "Status":              "",
                "Flag":                "",
                "Action Required":     "",
            }

            # ── Case 1: No PO reference at all ──────────────
            if not inv_po_ref or inv_po_ref in ("", "nan"):
                # Try to find PO by vendor + amount
                matched_po = self._find_po_by_vendor_amount(
                    inv_vendor, inv_amount, po_lookup, po_vendors
                )
                if matched_po:
                    result["Matched PO Number"]  = matched_po["po_number"]
                    result["PO Vendor"]          = matched_po["vendor_name"]
                    result["PO Amount (₹)"]      = matched_po["po_amount"]
                    result["Vendor Match Score"]  = matched_po["score"]
                    result["Status"]             = "⚠ Matched (No PO Ref)"
                    result["Flag"]               = "MISSING PO REF"
                    result["Action Required"]    = "Confirm PO reference with vendor"
                else:
                    result["Status"]          = "❌ No PO Reference — No Match Found"
                    result["Flag"]            = "UNMATCHED"
                    result["Action Required"] = "Contact vendor for PO number"

            # ── Case 2: PO reference given ───────────────────
            elif inv_po_ref in po_lookup:
                po_row  = po_lookup[inv_po_ref]
                po_amt  = po_row["po_amount"]
                po_vend = po_row["vendor_name"]

                # Vendor name check
                v_score = fuzzy_similarity(inv_vendor, po_vend)

                # Amount check
                variance     = inv_amount - po_amt
                variance_pct = abs(variance) / po_amt if po_amt > 0 else 0

                result["Matched PO Number"]  = inv_po_ref
                result["PO Vendor"]          = po_vend
                result["PO Amount (₹)"]      = po_amt
                result["Amount Variance (₹)"]= round(variance, 2)
                result["Variance %"]         = f"{variance_pct*100:.1f}%"
                result["Vendor Match Score"] = round(v_score, 3)

                # Duplicate check
                sig = (inv_po_ref, round(inv_amount, 0))
                if sig in seen_signatures:
                    result["Status"]          = "🔴 Duplicate Invoice"
                    result["Flag"]            = "DUPLICATE"
                    result["Action Required"] = f"Duplicate of {seen_signatures[sig]} — do not pay"
                elif variance_pct > self.tolerance:
                    result["Status"]          = "⚠ Amount Mismatch"
                    result["Flag"]            = "AMOUNT MISMATCH"
                    result["Action Required"] = (
                        f"Invoice is ₹{abs(variance):,.2f} "
                        f"{'higher' if variance > 0 else 'lower'} than PO — verify with vendor"
                    )
                elif v_score < 0.20:
                    result["Status"]          = "⚠ Vendor Name Mismatch"
                    result["Flag"]            = "VENDOR MISMATCH"
                    result["Action Required"] = "Vendor name on invoice differs from PO — confirm"
                else:
                    result["Status"]          = "✅ Matched"
                    result["Flag"]            = "MATCHED"
                    result["Action Required"] = "Clear for payment"

                seen_signatures[sig] = inv_no

            # ── Case 3: PO reference given but not found ─────
            else:
                result["Status"]          = "❌ PO Not Found"
                result["Flag"]            = "PO NOT FOUND"
                result["Action Required"] = f"PO {inv_po_ref} does not exist in register"

            results.append(result)

        self.results = pd.DataFrame(results)
        print(f"\n  Reconciliation complete — {len(results)} invoices processed")
        self._print_summary()
        return self.results

    def _find_po_by_vendor_amount(self, inv_vendor, inv_amount, po_lookup, po_vendors):
        """Fallback: match by vendor similarity + amount when PO ref is missing."""
        matched_vendor, score = best_vendor_match(inv_vendor, po_vendors, threshold=0.25)
        if not matched_vendor:
            return None
        for po_no, po_row in po_lookup.items():
            if po_row["vendor_name"] == matched_vendor:
                po_amt = po_row["po_amount"]
                if po_amt > 0:
                    diff_pct = abs(inv_amount - po_amt) / po_amt
                    if diff_pct <= 0.05:
                        return {**po_row.to_dict(), "score": round(score, 3), "po_number": po_no}
        return None

    def _print_summary(self):
        if self.results is None:
            return
        flags = self.results["Flag"].value_counts()
        total = len(self.results)
        print(f"\n  {'─'*40}")
        print(f"  RECONCILIATION SUMMARY")
        print(f"  {'─'*40}")
        print(f"  Total invoices:       {total}")
        for flag, count in flags.items():
            print(f"  {flag:<25} {count:>4}  ({count/total*100:.1f}%)")
        matched_amt = self.results[
            self.results["Flag"] == "MATCHED"]["Invoice Amount (₹)"].sum()
        risk_amt = self.results[
            self.results["Flag"].isin(["AMOUNT MISMATCH", "DUPLICATE", "UNMATCHED",
                                        "PO NOT FOUND"])]["Invoice Amount (₹)"].sum()
        print(f"\n  Cleared for payment:  ₹{matched_amt:>15,.2f}")
        print(f"  At risk / flagged:    ₹{risk_amt:>15,.2f}")
        print(f"  {'─'*40}")

    # ── STEP 3: GENERATE EXCEL REPORT ─────────────────────
    def export_report(self, output_path="Reconciliation_Report.xlsx"):
        """Generate a fully formatted 4-sheet Excel reconciliation report."""
        if self.results is None:
            raise ValueError("Run reconcile() before exporting.")

        wb = Workbook()

        self._build_summary_sheet(wb)
        self._build_full_results_sheet(wb)
        self._build_exceptions_sheet(wb)
        self._build_cleared_sheet(wb)

        # Remove default empty sheet
        if "Sheet" in wb.sheetnames:
            del wb["Sheet"]

        wb.save(output_path)
        print(f"\n  Report saved: {output_path}")
        return output_path

    # ── Sheet builders ─────────────────────────────────────
    def _sheet_style(self):
        thin = Side(style="thin", color="CCCCCC")
        return Border(left=thin, right=thin, top=thin, bottom=thin)

    def _hdr(self, ws, row, col, val, bg="1F3864", fg="FFFFFF", sz=10, bold=True):
        c = ws.cell(row=row, column=col, value=val)
        c.font = Font(name="Calibri", bold=bold, color=fg, size=sz)
        c.fill = PatternFill("solid", fgColor=bg)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = self._sheet_style()
        return c

    def _cell(self, ws, row, col, val, bg=None, color="000000", bold=False,
              fmt=None, align="left"):
        c = ws.cell(row=row, column=col, value=val)
        c.font = Font(name="Calibri", size=10, color=color, bold=bold)
        if bg:
            c.fill = PatternFill("solid", fgColor=bg)
        if fmt:
            c.number_format = fmt
        c.alignment = Alignment(horizontal=align, vertical="center")
        c.border = self._sheet_style()
        return c

    def _auto_width(self, ws):
        for col in ws.columns:
            max_len = max((len(str(c.value or "")) for c in col), default=8)
            ws.column_dimensions[get_column_letter(col[0].column)].width = min(max_len + 4, 40)

    def _build_summary_sheet(self, wb):
        ws = wb.create_sheet("Summary", 0)
        ws.row_dimensions[1].height = 32

        ws.merge_cells("A1:D1")
        c = ws["A1"]
        c.value = "SMART INVOICE RECONCILIATION ENGINE — EXECUTIVE SUMMARY"
        c.font = Font(name="Calibri", bold=True, size=14, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1F3864")
        c.alignment = Alignment(horizontal="center", vertical="center")

        ws["A3"] = "Report Generated"
        ws["B3"] = datetime.now().strftime("%d %B %Y, %I:%M %p")
        ws["A4"] = "Total Invoices Processed"
        ws["B4"] = len(self.results)
        ws["A5"] = "Total POs in Register"
        ws["B5"] = len(self.po_df)

        for r in [3, 4, 5]:
            ws.cell(r, 1).font = Font(name="Calibri", bold=True, size=10)
            ws.cell(r, 2).font = Font(name="Calibri", size=10)

        # Status breakdown
        ws["A7"] = "RECONCILIATION STATUS BREAKDOWN"
        ws["A7"].font = Font(name="Calibri", bold=True, size=11, color="1F3864")

        self._hdr(ws, 8, 1, "Status")
        self._hdr(ws, 8, 2, "Count")
        self._hdr(ws, 8, 3, "Total Amount (₹)")
        self._hdr(ws, 8, 4, "% of Invoices")

        flag_colors = {
            "MATCHED":          ("D5F5E3", "1E5631"),
            "AMOUNT MISMATCH":  ("FFF9C4", "7B4F00"),
            "MISSING PO REF":   ("FFF9C4", "7B4F00"),
            "DUPLICATE":        ("FDECEA", "7B0000"),
            "PO NOT FOUND":     ("FDECEA", "7B0000"),
            "UNMATCHED":        ("FDECEA", "7B0000"),
        }

        flags = self.results["Flag"].value_counts()
        total = len(self.results)
        r = 9
        for flag, count in flags.items():
            bg, fg = flag_colors.get(flag, ("FFFFFF", "000000"))
            amt = self.results[self.results["Flag"] == flag]["Invoice Amount (₹)"].sum()
            self._cell(ws, r, 1, flag,  bg=bg, color=fg, bold=True)
            self._cell(ws, r, 2, count, bg=bg, color=fg, align="center")
            c = self._cell(ws, r, 3, amt, bg=bg, color=fg, align="right")
            c.number_format = "#,##0.00"
            self._cell(ws, r, 4, f"{count/total*100:.1f}%", bg=bg, color=fg, align="center")
            r += 1

        # Financial summary
        ws.cell(r + 1, 1).value = "FINANCIAL SUMMARY"
        ws.cell(r + 1, 1).font = Font(name="Calibri", bold=True, size=11, color="1F3864")

        self._hdr(ws, r + 2, 1, "Category")
        self._hdr(ws, r + 2, 2, "Amount (₹)")

        cleared = self.results[self.results["Flag"] == "MATCHED"]["Invoice Amount (₹)"].sum()
        at_risk = self.results[
            self.results["Flag"].isin(["AMOUNT MISMATCH", "DUPLICATE",
                                        "UNMATCHED", "PO NOT FOUND"])
        ]["Invoice Amount (₹)"].sum()
        total_inv = self.results["Invoice Amount (₹)"].sum()

        fin_rows = [
            ("Total Invoice Value", total_inv, "FFFFFF"),
            ("Cleared for Payment", cleared,   "D5F5E3"),
            ("At Risk / Flagged",   at_risk,    "FDECEA"),
        ]
        for i, (lbl, val, bg) in enumerate(fin_rows, r + 3):
            self._cell(ws, i, 1, lbl,  bg=bg, bold=True)
            c = self._cell(ws, i, 2, val, bg=bg, align="right")
            c.number_format = "#,##0.00"

        self._auto_width(ws)

    def _build_full_results_sheet(self, wb):
        ws = wb.create_sheet("All Results")
        ws.row_dimensions[1].height = 30
        ws.row_dimensions[2].height = 20

        ws.merge_cells(f"A1:{get_column_letter(len(self.results.columns))}1")
        c = ws["A1"]
        c.value = "COMPLETE RECONCILIATION RESULTS"
        c.font = Font(name="Calibri", bold=True, size=12, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="2E75B6")
        c.alignment = Alignment(horizontal="center", vertical="center")

        cols = list(self.results.columns)
        for i, col in enumerate(cols, 1):
            self._hdr(ws, 2, i, col, bg="2E75B6")

        flag_bg = {
            "MATCHED":          "D5F5E3",
            "AMOUNT MISMATCH":  "FFF9C4",
            "MISSING PO REF":   "FFF9C4",
            "DUPLICATE":        "FDECEA",
            "PO NOT FOUND":     "FDECEA",
            "UNMATCHED":        "FDECEA",
        }

        for r_idx, (_, row) in enumerate(self.results.iterrows(), 3):
            bg = flag_bg.get(row["Flag"], "FFFFFF")
            if r_idx % 2 == 0 and row["Flag"] == "MATCHED":
                bg = "EBF5FB"
            for c_idx, col in enumerate(cols, 1):
                val = row[col]
                c = self._cell(ws, r_idx, c_idx, val, bg=bg)
                if "Amount" in col or "Variance" in col:
                    try:
                        float(val)
                        c.number_format = "#,##0.00"
                        c.alignment = Alignment(horizontal="right", vertical="center")
                    except (ValueError, TypeError):
                        pass

        ws.freeze_panes = "A3"
        self._auto_width(ws)

    def _build_exceptions_sheet(self, wb):
        ws = wb.create_sheet("Exceptions — Action Required")
        exception_flags = ["AMOUNT MISMATCH", "DUPLICATE", "PO NOT FOUND",
                           "UNMATCHED", "MISSING PO REF"]
        exceptions = self.results[self.results["Flag"].isin(exception_flags)].copy()

        ws.merge_cells(f"A1:{get_column_letter(len(exceptions.columns))}1")
        c = ws["A1"]
        c.value = f"EXCEPTIONS REQUIRING ACTION — {len(exceptions)} invoices"
        c.font = Font(name="Calibri", bold=True, size=12, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="C0392B")
        c.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 28

        cols = list(exceptions.columns)
        for i, col in enumerate(cols, 1):
            self._hdr(ws, 2, i, col, bg="C0392B")

        flag_bg = {
            "AMOUNT MISMATCH": "FFF9C4",
            "MISSING PO REF":  "FFF9C4",
            "DUPLICATE":       "FDECEA",
            "PO NOT FOUND":    "FDECEA",
            "UNMATCHED":       "FDECEA",
        }
        for r_idx, (_, row) in enumerate(exceptions.iterrows(), 3):
            bg = flag_bg.get(row["Flag"], "FFFFFF")
            for c_idx, col in enumerate(cols, 1):
                val = row[col]
                c = self._cell(ws, r_idx, c_idx, val, bg=bg)
                if "Amount" in col:
                    try:
                        float(val)
                        c.number_format = "#,##0.00"
                        c.alignment = Alignment(horizontal="right", vertical="center")
                    except (ValueError, TypeError):
                        pass

        ws.freeze_panes = "A3"
        self._auto_width(ws)

    def _build_cleared_sheet(self, wb):
        ws = wb.create_sheet("Cleared for Payment")
        cleared = self.results[self.results["Flag"] == "MATCHED"].copy()

        ws.merge_cells(f"A1:{get_column_letter(len(cleared.columns))}1")
        c = ws["A1"]
        c.value = f"CLEARED FOR PAYMENT — {len(cleared)} invoices"
        c.font = Font(name="Calibri", bold=True, size=12, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1E8449")
        c.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 28

        cols = list(cleared.columns)
        for i, col in enumerate(cols, 1):
            self._hdr(ws, 2, i, col, bg="1E8449")

        for r_idx, (_, row) in enumerate(cleared.iterrows(), 3):
            bg = "D5F5E3" if r_idx % 2 == 0 else "FFFFFF"
            for c_idx, col in enumerate(cols, 1):
                val = row[col]
                c = self._cell(ws, r_idx, c_idx, val, bg=bg)
                if "Amount" in col:
                    try:
                        float(val)
                        c.number_format = "#,##0.00"
                        c.alignment = Alignment(horizontal="right", vertical="center")
                    except (ValueError, TypeError):
                        pass

        # Total row
        total_row = len(cleared) + 3
        self._cell(ws, total_row, 1, "TOTAL CLEARED", bold=True, bg="1E8449",
                   color="FFFFFF")
        amt_col = cols.index("Invoice Amount (₹)") + 1
        total_amt = cleared["Invoice Amount (₹)"].sum()
        c = self._cell(ws, total_row, amt_col, total_amt, bold=True,
                       bg="1E8449", color="FFFFFF", align="right")
        c.number_format = "#,##0.00"

        ws.freeze_panes = "A3"
        self._auto_width(ws)
