"""
app.py  —  Smart Invoice Reconciliation Engine
Streamlit UI: upload two Excel files → get a full reconciliation report

Run:  streamlit run app.py
"""

import streamlit as st
import pandas as pd
import os
import tempfile
from reconciliation_engine import ReconciliationEngine

# ── PAGE CONFIG ────────────────────────────────────────────
st.set_page_config(
    page_title="Invoice Reconciliation Engine",
    page_icon="📋",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ── CUSTOM CSS ─────────────────────────────────────────────
st.markdown("""
<style>
    .main-header {
        background: linear-gradient(135deg, #1F3864, #2E75B6);
        padding: 2rem;
        border-radius: 12px;
        margin-bottom: 2rem;
        color: white;
        text-align: center;
    }
    .metric-card {
        background: #f8f9fa;
        border: 1px solid #e0e0e0;
        border-radius: 10px;
        padding: 1.2rem;
        text-align: center;
    }
    .status-matched    { color: #1E5631; font-weight: bold; }
    .status-mismatch   { color: #7B4F00; font-weight: bold; }
    .status-error      { color: #7B0000; font-weight: bold; }
    .flag-MATCHED       { background: #D5F5E3; padding: 3px 10px; border-radius: 5px; color: #1E5631; font-size: 0.85em; }
    .flag-MISMATCH      { background: #FFF9C4; padding: 3px 10px; border-radius: 5px; color: #7B4F00; font-size: 0.85em; }
    .flag-ERROR         { background: #FDECEA; padding: 3px 10px; border-radius: 5px; color: #7B0000; font-size: 0.85em; }
    div[data-testid="stMetricValue"] { font-size: 1.8rem; }
</style>
""", unsafe_allow_html=True)

# ── HEADER ─────────────────────────────────────────────────
st.markdown("""
<div class="main-header">
    <h1 style="margin:0; font-size:2rem;">📋 Smart Invoice Reconciliation Engine</h1>
    <p style="margin:0.5rem 0 0; opacity:0.85;">
        Upload your PO Register and Invoice file — get a complete reconciliation in seconds
    </p>
</div>
""", unsafe_allow_html=True)

# ── SIDEBAR ────────────────────────────────────────────────
with st.sidebar:
    st.markdown("### ⚙️ Settings")
    tolerance = st.slider(
        "Amount Tolerance (%)",
        min_value=0.0, max_value=10.0, value=2.0, step=0.5,
        help="Invoices within this % of the PO amount are considered matched"
    )
    vendor_threshold = st.slider(
        "Vendor Name Match Threshold",
        min_value=0.10, max_value=0.80, value=0.25, step=0.05,
        help="How similar vendor names need to be to count as a match (0 = any, 1 = exact)"
    )
    st.markdown("---")
    st.markdown("### 📁 Sample Files")
    st.markdown("No files? Run `generate_data.py` first to create sample data.")
    st.markdown("---")
    st.markdown("### 📖 How it works")
    st.markdown("""
1. Upload your **PO Register** (Excel)
2. Upload your **Invoice file** (Excel)
3. Engine fuzzy-matches vendor names
4. Flags mismatches, duplicates, missing POs
5. Download the full reconciliation report
    """)

# ── MAIN CONTENT ───────────────────────────────────────────
col1, col2 = st.columns(2)

with col1:
    st.markdown("#### 📄 Step 1 — Upload PO Register")
    po_file = st.file_uploader(
        "Purchase Orders Excel file",
        type=["xlsx", "xls"],
        key="po_upload",
        label_visibility="collapsed"
    )
    if po_file:
        st.success(f"✅ PO file uploaded: **{po_file.name}**")

with col2:
    st.markdown("#### 🧾 Step 2 — Upload Invoice File")
    inv_file = st.file_uploader(
        "Invoices Excel file",
        type=["xlsx", "xls"],
        key="inv_upload",
        label_visibility="collapsed"
    )
    if inv_file:
        st.success(f"✅ Invoice file uploaded: **{inv_file.name}**")

st.markdown("---")

# ── RUN RECONCILIATION ─────────────────────────────────────
if po_file and inv_file:
    if st.button("🚀 Run Reconciliation", type="primary", use_container_width=True):

        with st.spinner("Running reconciliation engine..."):
            # Save uploads to temp files
            with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as tmp_po:
                tmp_po.write(po_file.read())
                po_path = tmp_po.name

            with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as tmp_inv:
                tmp_inv.write(inv_file.read())
                inv_path = tmp_inv.name

            # Run engine
            engine = ReconciliationEngine(amount_tolerance_pct=tolerance)
            engine.load_po(po_path)
            engine.load_invoices(inv_path)
            results = engine.reconcile()

            # Export report
            report_path = tempfile.mktemp(suffix=".xlsx")
            engine.export_report(report_path)

            # Clean up temp inputs
            os.unlink(po_path)
            os.unlink(inv_path)

        st.success("✅ Reconciliation complete!")

        # ── SUMMARY METRICS ────────────────────────────────
        st.markdown("### 📊 Summary")
        total      = len(results)
        matched    = len(results[results["Flag"] == "MATCHED"])
        mismatches = len(results[results["Flag"] == "AMOUNT MISMATCH"])
        duplicates = len(results[results["Flag"] == "DUPLICATE"])
        no_po      = len(results[results["Flag"].isin(["PO NOT FOUND", "UNMATCHED"])])
        missing_ref= len(results[results["Flag"] == "MISSING PO REF"])

        cleared_amt = results[results["Flag"] == "MATCHED"]["Invoice Amount (₹)"].sum()
        risk_amt    = results[results["Flag"].isin(
            ["AMOUNT MISMATCH", "DUPLICATE", "PO NOT FOUND", "UNMATCHED"]
        )]["Invoice Amount (₹)"].sum()

        m1, m2, m3, m4, m5 = st.columns(5)
        m1.metric("Total Invoices",      total)
        m2.metric("✅ Matched",           matched, f"{matched/total*100:.0f}%")
        m3.metric("⚠ Mismatches",        mismatches)
        m4.metric("🔴 Duplicates",        duplicates)
        m5.metric("❌ No PO Found",       no_po)

        f1, f2 = st.columns(2)
        f1.metric("💰 Cleared for Payment",
                  f"₹{cleared_amt:,.0f}",
                  f"{cleared_amt/results['Invoice Amount (₹)'].sum()*100:.1f}% of total")
        f2.metric("⚠ At Risk Amount",
                  f"₹{risk_amt:,.0f}",
                  f"{risk_amt/results['Invoice Amount (₹)'].sum()*100:.1f}% of total",
                  delta_color="inverse")

        # ── RESULTS TABLE ───────────────────────────────────
        st.markdown("### 📋 Detailed Results")

        # Filter
        filter_opt = st.selectbox(
            "Filter by status",
            ["All", "✅ Matched", "⚠ Amount Mismatch", "🔴 Duplicate",
             "❌ PO Not Found", "⚠ Missing PO Ref"]
        )

        filter_map = {
            "All":                  results,
            "✅ Matched":            results[results["Flag"] == "MATCHED"],
            "⚠ Amount Mismatch":    results[results["Flag"] == "AMOUNT MISMATCH"],
            "🔴 Duplicate":          results[results["Flag"] == "DUPLICATE"],
            "❌ PO Not Found":       results[results["Flag"].isin(["PO NOT FOUND", "UNMATCHED"])],
            "⚠ Missing PO Ref":     results[results["Flag"] == "MISSING PO REF"],
        }

        display_df = filter_map[filter_opt]

        def color_flag(val):
            colors = {
                "MATCHED":         "background-color: #D5F5E3; color: #1E5631",
                "AMOUNT MISMATCH": "background-color: #FFF9C4; color: #7B4F00",
                "MISSING PO REF":  "background-color: #FFF9C4; color: #7B4F00",
                "DUPLICATE":       "background-color: #FDECEA; color: #7B0000",
                "PO NOT FOUND":    "background-color: #FDECEA; color: #7B0000",
                "UNMATCHED":       "background-color: #FDECEA; color: #7B0000",
            }
            return colors.get(val, "")

        styled = display_df.style.applymap(
            color_flag, subset=["Flag"]
        ).format({
            "Invoice Amount (₹)": "₹{:,.2f}",
            "PO Amount (₹)": lambda x: f"₹{float(x):,.2f}" if x != "" else "—",
            "Amount Variance (₹)": lambda x: f"₹{float(x):,.2f}" if x != "" else "—",
        })

        st.dataframe(styled, use_container_width=True, height=420)

        # ── EXCEPTIONS BREAKDOWN ────────────────────────────
        if mismatches + duplicates + no_po + missing_ref > 0:
            st.markdown("### 🚨 Exceptions Requiring Action")
            exceptions = results[results["Flag"] != "MATCHED"]

            with st.expander(f"View {len(exceptions)} exceptions"):
                for _, row in exceptions.iterrows():
                    icon = "⚠️" if row["Flag"] in ["AMOUNT MISMATCH", "MISSING PO REF"] else "🔴"
                    st.markdown(
                        f"{icon} **{row['Invoice Number']}** — {row['Invoice Vendor']} — "
                        f"₹{row['Invoice Amount (₹)']:,.2f}  \n"
                        f"&nbsp;&nbsp;&nbsp;&nbsp;*{row['Flag']}:* {row['Action Required']}"
                    )

        # ── DOWNLOAD ────────────────────────────────────────
        st.markdown("---")
        st.markdown("### 📥 Download Report")
        with open(report_path, "rb") as f:
            report_bytes = f.read()
        os.unlink(report_path)

        st.download_button(
            label="⬇️ Download Full Reconciliation Report (Excel)",
            data=report_bytes,
            file_name=f"Reconciliation_Report_{pd.Timestamp.now().strftime('%Y%m%d_%H%M')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            use_container_width=True,
        )
        st.caption("Report contains 4 sheets: Summary · All Results · Exceptions · Cleared for Payment")

else:
    st.info("👆 Upload both files above to start the reconciliation engine.")
    st.markdown("""
    #### What this engine detects automatically:
    | Issue | What it means |
    |-------|---------------|
    | ✅ **Matched** | Invoice amount and vendor match the PO — safe to pay |
    | ⚠ **Amount Mismatch** | Vendor billed a different amount than the approved PO |
    | 🔴 **Duplicate** | Same invoice submitted twice — would result in double payment |
    | ❌ **PO Not Found** | Invoice references a PO that doesn't exist in the register |
    | ⚠ **Missing PO Ref** | Vendor didn't include a PO number — engine tries to match anyway |
    """)
