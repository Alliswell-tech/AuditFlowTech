# AuditFlowMain.py
import streamlit as st

st.set_page_config(page_title="AuditFlow Suite", page_icon="🚀", layout="wide")

st.title("🚀 AuditFlow Suite")
st.markdown("""
Welcome to **AuditFlow**, your AI-powered assistant for streamlined GST audits.

This toolkit is designed to automate and simplify the reconciliation process. Please use the navigation panel on the left to access the tools.

### Our Tools

1.  **Invoice Extraction**
    -   This tool uses advanced AI and OCR to automatically extract data from your supplier invoices (PDFs or images).
    -   It captures key details like GSTIN, invoice number, dates, and amounts, then validates the supplier's GSTIN status via an API.
    -   The final extracted data is saved into a structured `Purchase Invoices.xlsx` file, ready for the next step.

2.  **Invoice ↔ Ledger Reconciliation**
    -   This tool reconciles the `Purchase Invoices.xlsx` file (generated from the first tool) against your own `Purchase_Ledger.xlsx`.
    -   It performs a detailed, field-by-field comparison, matching entries based on invoice number, GSTIN, dates, and amounts within user-defined tolerances.
    -   The output is a comprehensive Excel report categorizing data into `Matched`, `Invoices Only`, `Ledger Only`, and an `Exception Report` for any discrepancies.

3.  **GSTR-2B ↔ Ledger Reconciliation**
    -   This tool reconciles your `Purchase_Ledger.xlsx` with the GSTR-2B data downloaded from the GST portal.
    -   Similar to the previous reconciliation, it matches records and identifies discrepancies in amounts, dates, or missing entries.
    -   The result is another detailed Excel report that highlights matches, items only in your ledger, items only in GSTR-2B, and exceptions.
""")

st.caption("Created by Nandeesh & Akanksha — AuditFlow")
