# pages/3_GSTR2B_Reco.py
import streamlit as st
from AuditflowGSTReco import run_gstr2b_ledger_reco  # <-- This name is correct

st.set_page_config(page_title="GSTR2B ↔ Ledger Reco", page_icon="📊", layout="wide")

run_gstr2b_ledger_reco() # <-- This call is also correct