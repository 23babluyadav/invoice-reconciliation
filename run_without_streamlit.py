"""
run_without_streamlit.py
Run the full reconciliation engine from the command line.
No Streamlit needed — just Python + pandas + openpyxl.

Usage:
    python run_without_streamlit.py
    python run_without_streamlit.py --po my_po_file.xlsx --inv my_invoices.xlsx
    python run_without_streamlit.py --tolerance 5.0
"""

import argparse
import os
from reconciliation_engine import ReconciliationEngine

def main():
    parser = argparse.ArgumentParser(
        description="Smart Invoice Reconciliation Engine"
    )
    parser.add_argument(
        "--po",  default="purchase_orders.xlsx",
        help="Path to PO Register Excel file (default: purchase_orders.xlsx)"
    )
    parser.add_argument(
        "--inv", default="invoices.xlsx",
        help="Path to Invoices Excel file (default: invoices.xlsx)"
    )
    parser.add_argument(
        "--tolerance", type=float, default=2.0,
        help="Amount tolerance %% (default: 2.0)"
    )
    parser.add_argument(
        "--output", default="Reconciliation_Report.xlsx",
        help="Output report file name"
    )
    args = parser.parse_args()

    print("=" * 55)
    print("  SMART INVOICE RECONCILIATION ENGINE")
    print("=" * 55)

    # Check files exist
    if not os.path.exists(args.po):
        print(f"\n  ERROR: PO file not found: {args.po}")
        print("  Run  python generate_data.py  first to create sample data.")
        return

    if not os.path.exists(args.inv):
        print(f"\n  ERROR: Invoice file not found: {args.inv}")
        print("  Run  python generate_data.py  first to create sample data.")
        return

    print(f"\n  PO File:        {args.po}")
    print(f"  Invoice File:   {args.inv}")
    print(f"  Tolerance:      {args.tolerance}%")
    print(f"  Output:         {args.output}")
    print()

    # Run engine
    engine = ReconciliationEngine(amount_tolerance_pct=args.tolerance)
    engine.load_po(args.po)
    engine.load_invoices(args.inv)
    engine.reconcile()
    engine.export_report(args.output)

    print(f"\n  Done! Open {args.output} to see the full report.")
    print("=" * 55)

if __name__ == "__main__":
    main()
