# pages/2_Invoice_Ledger_Reco.py
import streamlit as st
from AuditflowBooks import run_invoice_ledger_reco

st.set_page_config(page_title="Invoice ↔ Ledger Reco", page_icon="📚", layout="wide")

run_invoice_ledger_reco()
