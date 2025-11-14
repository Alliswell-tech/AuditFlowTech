# pages/1_Invoice_Extraction.py
# Streamlit auto-detects files inside pages/ as separate pages.
import streamlit as st
from AuditflowInvoice import run_invoice_extraction

# Optional page config for this page
st.set_page_config(page_title="Invoice Extraction", page_icon="🤖", layout="wide")

# call the wrapped function to render the full UI for this module
run_invoice_extraction()
