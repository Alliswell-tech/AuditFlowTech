# AuditflowGSTReco.py
import streamlit as st
import pandas as pd
import numpy as np
import io, os, uuid, hashlib
from datetime import datetime, timedelta
from dateutil import parser as dateparser
from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation

# fuzzy lib
try:
    from rapidfuzz import fuzz
    def fuzzy_ratio(a, b):
        return int(fuzz.token_set_ratio(str(a), str(b)))
except Exception:
    from difflib import SequenceMatcher
    def fuzzy_ratio(a, b):
        return int(SequenceMatcher(None, str(a), str(b)).ratio() * 100)

################################################################################
# Helper utilities
################################################################################
def sha256_bytes(b: bytes):
    import hashlib
    h = hashlib.sha256()
    h.update(b)
    return h.hexdigest()

def normalize_gstin(gstin):
    if pd.isna(gstin):
        return ""
    s = str(gstin).strip().upper().replace(" ", "")
    return s

def pan_from_gstin(gstin):
    g = normalize_gstin(gstin)
    if len(g) >= 12:
        return g[2:12]
    return ""

def normalize_invoice_no(inv):
    if pd.isna(inv):
        return ""
    s = str(inv).strip().upper()
    s = s.replace(" ", "").replace("-", "").replace("/", "")
    return s

def parse_date_indian(s):
    if s is None or (isinstance(s, float) and np.isnan(s)) or (isinstance(s, str) and s.strip()==""):
        return None
    # If already a pandas datetime.date or datetime
    try:
        if hasattr(s, "date") and not isinstance(s, str):
            return s.date() if hasattr(s, "date") else s
    except Exception:
        pass
    try:
        return dateparser.parse(str(s), dayfirst=True, fuzzy=True).date()
    except Exception:
        import re
        m = re.search(r'(\d{1,2})[./-](\d{1,2})[./-](\d{2,4})', str(s))
        if m:
            d,mn,y = m.groups()
            if len(y) == 2:
                y = "20"+y
            try:
                return datetime(int(y), int(mn), int(d)).date()
            except:
                return None
        return None

def to_float_safe(x):
    if pd.isna(x):
        return np.nan
    try:
        s = str(x)
        # remove currency symbols and spaces
        s = s.replace(",", "").replace("₹", "").strip()
        return float(s)
    except:
        try:
            return float(x)
        except:
            return np.nan

# Ledger header detection: try multiple header rows to find required columns
def read_ledger_detect_header(buffer):
    """
    Attempts to read ledger excel with guess of header row.
    Returns DataFrame and header_row_index (0-based).
    """
    # Candidate header row indices to try (0..6)
    for header_row in range(0, 7):
        try:
            df = pd.read_excel(io.BytesIO(buffer), header=header_row, engine="openpyxl")
        except Exception:
            # try again with pandas default engine
            try:
                df = pd.read_excel(io.BytesIO(buffer), header=header_row)
            except Exception:
                continue
        cols = [str(c).strip().lower() for c in df.columns]
        # check presence of invoice number or gstin columns
        if any("invoice" in c for c in cols) and any("gst" in c for c in cols):
            return df, header_row
    # fallback: read with header=0
    df = pd.read_excel(io.BytesIO(buffer), engine="openpyxl")
    return df, 0

################################################################################
# Main callable function (for multipage usage)
################################################################################
def run_gstr2b_ledger_reco():
    st.title("📊 AuditFlow - GSTR2B ↔ Ledger Reconciliation")

    ################################################################################
    # UI Inputs
    ################################################################################
    # Sidebar for creator information
    with st.sidebar:
        st.header("Created by")
        st.write("**Nandeesh**")
        st.write("**Akanksha Gupta**")

    st.markdown("Upload the two Excel files (GSTR2B.xlsx and Purchase_Ledger.xlsx).")
    # Create two columns for inputs and outputs
    col1, col2 = st.columns(2)

    with col1:
        st.subheader("Inputs")
        gstr2b_file = st.file_uploader("GSTR2B.xlsx", type=["xlsx","xls"], key="gstr2b")
        ledger_file = st.file_uploader("Purchase_Ledger.xlsx", type=["xlsx","xls"], key="led")
        st.text("Set per-field tolerances (absolute amounts).")
        date_tolerance_days = st.number_input("Invoice Date tolerance (days)", min_value=0, value=0, step=1)
        tol_taxable = st.number_input("Taxable Value tolerance (₹)", min_value=0.0, value=0.0, step=1.0)
        tol_igst = st.number_input("IGST tolerance (₹)", min_value=0.0, value=0.0, step=1.0)
        tol_cgst = st.number_input("CGST tolerance (₹)", min_value=0.0, value=0.0, step=1.0)
        tol_sgst = st.number_input("SGST tolerance (₹)", min_value=0.0, value=0.0, step=1.0)
        tol_total = st.number_input("Invoice Total tolerance (₹)", min_value=0.0, value=0.0, step=1.0)
        st.text_input("User ID (optional) – enter auditor/company GSTIN or name", key="user_id")
        run_btn = st.button("Run Reconciliation")

    ################################################################################
    # Main processing
    ################################################################################
    with col2:
        st.subheader("Reconciliation Results")
        if run_btn:
            start_run_time = datetime.utcnow()
            # --- guard: require both files ---
            if gstr2b_file is None or ledger_file is None:
                st.error("Both files are required.")
                st.stop()

            # --- read files & hashes ---
            gstr2b_bytes = gstr2b_file.read()
            ledger_bytes = ledger_file.read()
            gstr2b_hash = sha256_bytes(gstr2b_bytes)
            ledger_hash = sha256_bytes(ledger_bytes)

            st.info("Loading files...")
            try:
                gstr2b_raw = pd.read_excel(io.BytesIO(gstr2b_bytes), engine="openpyxl", skiprows=3, header=1)
            except Exception as e:
                st.error(f"Cannot read GSTR2B.xlsx: {e}")
                st.stop()

            try:
                led_raw, led_header_row = read_ledger_detect_header(ledger_bytes)
            except Exception as e:
                st.error(f"Cannot read Purchase_Ledger.xlsx: {e}")
                st.stop()

            st.info("Normalizing and mapping columns...")

            # Standardize column keys
            gstr2b_raw.columns = [str(c).strip() for c in gstr2b_raw.columns]
            led_raw.columns = [str(c).strip() for c in led_raw.columns]

            # Map GSTR2B columns
            def map_column(df_cols, candidates):
                for c in candidates:
                    if c in df_cols:
                        return c
                for c in df_cols:
                    low = str(c).lower()
                    for cand in candidates:
                        if cand.lower() in low:
                            return c
                return None

            # GSTR2B mapping
            gstr2b_cols = list(gstr2b_raw.columns)
            GSTR2B_COL_invoice_no = map_column(gstr2b_cols, ["Invoice Number", "Invoice No", "InvNo"])
            GSTR2B_COL_gstin = map_column(gstr2b_cols, ["GSTIN", "Supplier GSTIN", "GSTIN of Supplier"])
            GSTR2B_COL_name = map_column(gstr2b_cols, ["Legal/Trade Name", "Supplier Name", "Name"])
            GSTR2B_COL_date = map_column(gstr2b_cols, ["Invoice Date", "Date"])
            GSTR2B_COL_taxable = map_column(gstr2b_cols, ["Taxable Value", "Taxable Amount"])
            GSTR2B_COL_igst = map_column(gstr2b_cols, ["IGST","IGST Amount"])
            GSTR2B_COL_cgst = map_column(gstr2b_cols, ["CGST","CGST Amount"])
            GSTR2B_COL_sgst = map_column(gstr2b_cols, ["SGST","SGST Amount"])
            GSTR2B_COL_total = map_column(gstr2b_cols, ["Invoice Value","Total"])

            # Ledger mapping
            led_cols = list(led_raw.columns)
            LED_COL_invoice_no = map_column(led_cols, ["Invoice Number","Invoice No","InvNo"])
            LED_COL_gstin = map_column(led_cols, ["GSTIN","Supplier GSTIN"])
            LED_COL_name = map_column(led_cols, ["Legal/Trade Name","Supplier Name","Name"])
            LED_COL_date = map_column(led_cols, ["Date","Invoice Date"])
            LED_COL_taxable = map_column(led_cols, ["Taxable Value","Taxable"])
            LED_COL_igst = map_column(led_cols, ["IGST"])
            LED_COL_cgst = map_column(led_cols, ["CGST"])
            LED_COL_sgst = map_column(led_cols, ["SGST"])
            LED_COL_total = map_column(led_cols, ["Invoice Value","Total"])

            # Basic existence checks
            missing_gstr2b_cols = []
            if GSTR2B_COL_invoice_no is None:
                missing_gstr2b_cols.append("Invoice Number")
            if GSTR2B_COL_gstin is None:
                missing_gstr2b_cols.append("GSTIN")
            if GSTR2B_COL_date is None:
                missing_gstr2b_cols.append("Invoice Date")
            if GSTR2B_COL_taxable is None:
                missing_gstr2b_cols.append("Taxable Value")
            if GSTR2B_COL_total is None:
                missing_gstr2b_cols.append("Invoice Value")
            if missing_gstr2b_cols:
                st.error(f"GSTR2B.xlsx missing expected columns (or differently named): {missing_gstr2b_cols}")
                st.stop()

            missing_led_cols = []
            if LED_COL_invoice_no is None:
                missing_led_cols.append("Invoice Number")
            if LED_COL_gstin is None:
                missing_led_cols.append("GSTIN")
            if LED_COL_date is None:
                missing_led_cols.append("Invoice Date")
            if LED_COL_taxable is None:
                missing_led_cols.append("Taxable Value")
            if LED_COL_total is None:
                missing_led_cols.append("Invoice Value")
            if missing_led_cols:
                st.error(f"Purchase_Ledger.xlsx missing expected columns (or differently named): {missing_led_cols}")
                st.stop()

            # Prepare normalized dataframes
            gstr2b_df = pd.DataFrame()
            gstr2b_df["GSTR2B_rowid"] = ["GSTR2B_"+str(i+1) for i in range(len(gstr2b_raw))]
            gstr2b_df["GSTR2B_InvoiceNumber_raw"] = gstr2b_raw[GSTR2B_COL_invoice_no].astype(str)
            gstr2b_df["GSTR2B_InvoiceNumber"] = gstr2b_df["GSTR2B_InvoiceNumber_raw"].apply(normalize_invoice_no)
            gstr2b_df["GSTR2B_GSTIN_raw"] = gstr2b_raw[GSTR2B_COL_gstin].astype(str)
            gstr2b_df["GSTR2B_GSTIN"] = gstr2b_df["GSTR2B_GSTIN_raw"].apply(normalize_gstin)
            gstr2b_df["GSTR2B_Name"] = gstr2b_raw[GSTR2B_COL_name].astype(str) if GSTR2B_COL_name else ""
            gstr2b_df["GSTR2B_InvoiceDate_raw"] = gstr2b_raw[GSTR2B_COL_date]
            gstr2b_df["GSTR2B_InvoiceDate"] = gstr2b_df["GSTR2B_InvoiceDate_raw"].apply(parse_date_indian)
            gstr2b_df["GSTR2B_Taxable"] = gstr2b_raw[GSTR2B_COL_taxable].apply(to_float_safe)
            gstr2b_df["GSTR2B_IGST"] = gstr2b_raw[GSTR2B_COL_igst].apply(to_float_safe) if GSTR2B_COL_igst else np.nan
            gstr2b_df["GSTR2B_CGST"] = gstr2b_raw[GSTR2B_COL_cgst].apply(to_float_safe) if GSTR2B_COL_cgst else np.nan
            gstr2b_df["GSTR2B_SGST"] = gstr2b_raw[GSTR2B_COL_sgst].apply(to_float_safe) if GSTR2B_COL_sgst else np.nan
            gstr2b_df["GSTR2B_Total"] = gstr2b_raw[GSTR2B_COL_total].apply(to_float_safe)

            led_df = pd.DataFrame()
            led_df["LED_rowid"] = ["LED_"+str(i+1) for i in range(len(led_raw))]
            led_df["LED_InvoiceNumber_raw"] = led_raw[LED_COL_invoice_no].astype(str)
            led_df["LED_InvoiceNumber"] = led_df["LED_InvoiceNumber_raw"].apply(normalize_invoice_no)
            led_df["LED_GSTIN_raw"] = led_raw[LED_COL_gstin].astype(str)
            led_df["LED_GSTIN"] = led_df["LED_GSTIN_raw"].apply(normalize_gstin)
            led_df["LED_Name"] = led_raw[LED_COL_name].astype(str) if LED_COL_name else ""
            led_df["LED_InvoiceDate_raw"] = led_raw[LED_COL_date]
            led_df["LED_InvoiceDate"] = led_df["LED_InvoiceDate_raw"].apply(parse_date_indian)
            led_df["LED_Taxable"] = led_raw[LED_COL_taxable].apply(to_float_safe)
            led_df["LED_IGST"] = led_raw[LED_COL_igst].apply(to_float_safe) if LED_COL_igst else np.nan
            led_df["LED_CGST"] = led_raw[LED_COL_cgst].apply(to_float_safe) if LED_COL_cgst else np.nan
            led_df["LED_SGST"] = led_raw[LED_COL_sgst].apply(to_float_safe) if LED_COL_sgst else np.nan
            led_df["LED_Total"] = led_raw[LED_COL_total].apply(to_float_safe)

            # Build lookups
            gstr2b_number_set = set(gstr2b_df["GSTR2B_InvoiceNumber"].fillna("").tolist())
            led_number_set = set(led_df["LED_InvoiceNumber"].fillna("").tolist())

            # duplicates detection
            led_dup_groups = led_df.groupby(["LED_InvoiceNumber","LED_GSTIN"]).size().reset_index(name="count")
            led_dup_groups = led_dup_groups[led_dup_groups["count"]>1]

            gstr2b_dup_groups = gstr2b_df.groupby(["GSTR2B_InvoiceNumber","GSTR2B_GSTIN"]).size().reset_index(name="count")
            gstr2b_dup_groups = gstr2b_dup_groups[gstr2b_dup_groups["count"]>1]

            # Prepare result containers
            matched_rows = []
            gstr2b_only_rows = []
            books_only_rows = []
            exception_rows = []

            # Build maps for easy fetching
            led_by_no_map = {}
            for _, r in led_df.iterrows():
                led_by_no_map.setdefault(r["LED_InvoiceNumber"], []).append(r)

            # Keep track of consumed ledger rows
            led_consumed = set()
            gstr2b_consumed = set()

            st.info("Performing deterministic matching per spec (Invoice# -> GSTIN -> tolerances).")
            progress_bar = st.progress(0)
            total = len(gstr2b_df) if len(gstr2b_df) > 0 else 1
            for idx, gstr2b_row in enumerate(gstr2b_df.itertuples(index=False)):
                progress_bar.progress(int((idx+1)/total*100))
                norm_no = gstr2b_row.GSTR2B_InvoiceNumber
                
                # 1) if invoice number exists in ledger
                if norm_no in led_by_no_map and norm_no != "":
                    candidates = led_by_no_map[norm_no]
                    # we will try to find a ledger with same GSTIN first
                    chosen = None
                    for led in candidates:
                        if led["LED_GSTIN"] == gstr2b_row.GSTR2B_GSTIN:
                            chosen = led
                            break
                    # if none with same GSTIN, choose first candidate (but will be flagged GSTIN mismatch)
                    if chosen is None:
                        chosen = candidates[0]

                    # Now compare GSTIN exact
                    if gstr2b_row.GSTR2B_GSTIN != chosen["LED_GSTIN"]:
                        # Exception E_GSTIN_MISMATCH
                        exception_rows.append({
                            "Exception Code": "E_GSTIN_MISMATCH",
                            "Exception Tag": "GSTIN mismatch between GSTR2B and Ledger",
                            "Invoice Number": gstr2b_row.GSTR2B_InvoiceNumber_raw,
                            "GSTIN (GSTR2B)": gstr2b_row.GSTR2B_GSTIN,
                            "GSTIN (Ledger)": chosen["LED_GSTIN"],
                            "Supplier Name": gstr2b_row.GSTR2B_Name,
                            "Invoice Date (GSTR2B)": gstr2b_row.GSTR2B_InvoiceDate,
                            "Invoice Date (Ledger)": chosen["LED_InvoiceDate"],
                            "Date Diff": "" if (gstr2b_row.GSTR2B_InvoiceDate is None or chosen["LED_InvoiceDate"] is None) else abs((gstr2b_row.GSTR2B_InvoiceDate - chosen["LED_InvoiceDate"]).days),
                            "Taxable (GSTR2B)": gstr2b_row.GSTR2B_Taxable,
                            "Taxable (Ledger)": chosen["LED_Taxable"],
                            "Taxable Diff": "" if (pd.isna(gstr2b_row.GSTR2B_Taxable) or pd.isna(chosen["LED_Taxable"])) else (chosen["LED_Taxable"] - gstr2b_row.GSTR2B_Taxable),
                            "IGST (GSTR2B)": gstr2b_row.GSTR2B_IGST,
                            "IGST (Ledger)": chosen["LED_IGST"],
                            "IGST Diff": "" if (pd.isna(gstr2b_row.GSTR2B_IGST) or pd.isna(chosen["LED_IGST"])) else (chosen["LED_IGST"] - gstr2b_row.GSTR2B_IGST),
                            "CGST (GSTR2B)": gstr2b_row.GSTR2B_CGST,
                            "CGST (Ledger)": chosen["LED_CGST"],
                            "CGST Diff": "" if (pd.isna(gstr2b_row.GSTR2B_CGST) or pd.isna(chosen["LED_CGST"])) else (chosen["LED_CGST"] - gstr2b_row.GSTR2B_CGST),
                            "SGST (GSTR2B)": gstr2b_row.GSTR2B_SGST,
                            "SGST (Ledger)": chosen["LED_SGST"],
                            "SGST Diff": "" if (pd.isna(gstr2b_row.GSTR2B_SGST) or pd.isna(chosen["LED_SGST"])) else (chosen["LED_SGST"] - gstr2b_row.GSTR2B_SGST),
                            "Invoice Value (GSTR2B)": gstr2b_row.GSTR2B_Total,
                            "Invoice Value (Ledger)": chosen["LED_Total"],
                            "Invoice Value Diff": "" if (pd.isna(gstr2b_row.GSTR2B_Total) or pd.isna(chosen["LED_Total"])) else (chosen["LED_Total"] - gstr2b_row.GSTR2B_Total),
                            "Remarks": "GSTIN differs between GSTR2B and ledger."
                        })
                        # mark consumed so the ledger row won't appear in Books Only
                        led_consumed.add(chosen["LED_rowid"])
                        gstr2b_consumed.add(gstr2b_row.GSTR2B_rowid)
                        continue  # move to next GSTR2B row

                    # GSTIN matched; now check date and amounts within tolerances
                    # date
                    date_ok = True
                    date_diff_days = ""
                    if gstr2b_row.GSTR2B_InvoiceDate is None or chosen["LED_InvoiceDate"] is None:
                        # if either missing, treat as mismatch (exception)
                        date_ok = False
                    else:
                        date_diff_days = abs((gstr2b_row.GSTR2B_InvoiceDate - chosen["LED_InvoiceDate"]).days)
                        if date_diff_days > date_tolerance_days:
                            date_ok = False

                    # taxable
                    taxable_ok = True
                    taxable_diff = None
                    if pd.isna(gstr2b_row.GSTR2B_Taxable) or pd.isna(chosen["LED_Taxable"]):
                        taxable_ok = False
                    else:
                        taxable_diff = abs(gstr2b_row.GSTR2B_Taxable - chosen["LED_Taxable"])
                        if taxable_diff > tol_taxable:
                            taxable_ok = False

                    # IGST
                    igst_ok = True
                    if not (pd.isna(gstr2b_row.GSTR2B_IGST) or pd.isna(chosen["LED_IGST"])):  # both present
                        if abs(gstr2b_row.GSTR2B_IGST - chosen["LED_IGST"]) > tol_igst:
                            igst_ok = False
                    else:
                        # if both NaN treat as ok; if one missing -> not ok
                        if pd.isna(gstr2b_row.GSTR2B_IGST) != pd.isna(chosen["LED_IGST"]):
                            igst_ok = False

                    # CGST
                    cgst_ok = True
                    if not (pd.isna(gstr2b_row.GSTR2B_CGST) or pd.isna(chosen["LED_CGST"])):  # both present
                        if abs(gstr2b_row.GSTR2B_CGST - chosen["LED_CGST"]) > tol_cgst:
                            cgst_ok = False
                    else:
                        if pd.isna(gstr2b_row.GSTR2B_CGST) != pd.isna(chosen["LED_CGST"]):
                            cgst_ok = False

                    # SGST
                    sgst_ok = True
                    if not (pd.isna(gstr2b_row.GSTR2B_SGST) or pd.isna(chosen["LED_SGST"])):  # both present
                        if abs(gstr2b_row.GSTR2B_SGST - chosen["LED_SGST"]) > tol_sgst:
                            sgst_ok = False
                    else:
                        if pd.isna(gstr2b_row.GSTR2B_SGST) != pd.isna(chosen["LED_SGST"]):
                            sgst_ok = False

                    # total
                    total_ok = True
                    if pd.isna(gstr2b_row.GSTR2B_Total) or pd.isna(chosen["LED_Total"]):
                        total_ok = False
                    else:
                        if abs(gstr2b_row.GSTR2B_Total - chosen["LED_Total"]) > tol_total:
                            total_ok = False

                    # If all OK -> Matched_Data row
                    if date_ok and taxable_ok and igst_ok and cgst_ok and sgst_ok and total_ok:
                        matched_rows.append({
                            "Invoice Number": gstr2b_row.GSTR2B_InvoiceNumber_raw,
                            "GSTIN": gstr2b_row.GSTR2B_GSTIN,
                            "Supplier Name": gstr2b_row.GSTR2B_Name,
                            "Invoice Date (GSTR2B)": gstr2b_row.GSTR2B_InvoiceDate,
                            "Invoice Date (Ledger)": chosen["LED_InvoiceDate"],
                            "Date Diff Days": date_diff_days,
                            "Taxable (GSTR2B)": gstr2b_row.GSTR2B_Taxable,
                            "Taxable (Ledger)": chosen["LED_Taxable"],
                            "IGST (GSTR2B)": gstr2b_row.GSTR2B_IGST,
                            "IGST (Ledger)": chosen["LED_IGST"],
                            "CGST (GSTR2B)": gstr2b_row.GSTR2B_CGST,
                            "CGST (Ledger)": chosen["LED_CGST"],
                            "SGST (GSTR2B)": gstr2b_row.GSTR2B_SGST,
                            "SGST (Ledger)": chosen["LED_SGST"],
                            "Invoice Value (GSTR2B)": gstr2b_row.GSTR2B_Total,
                            "Invoice Value (Ledger)": chosen["LED_Total"],
                            "LED_rowid": chosen["LED_rowid"],
                            "GSTR2B_rowid": gstr2b_row.GSTR2B_rowid
                        })
                        # mark ledger and GSTR2B as consumed
                        led_consumed.add(chosen["LED_rowid"])
                        gstr2b_consumed.add(gstr2b_row.GSTR2B_rowid)
                    else:
                        # Build exception rows with specific codes according to failing checks
                        if not date_ok:
                            code = "E_DATE_MISMATCH"
                            tag = "Invoice Date mismatch beyond tolerance level"
                        elif not taxable_ok:
                            code = "E_TAXABLE_MISMATCH"
                            tag = "Taxable Value beyond tolerance level"
                        elif not igst_ok:
                            code = "E_IGST_MISMATCH"
                            tag = "IGST beyond tolerance level"
                        elif not cgst_ok:
                            code = "E_CGST_MISMATCH"
                            tag = "CGST beyond tolerance level"
                        elif not sgst_ok:
                            code = "E_SGST_MISMATCH"
                            tag = "SGST beyond tolerance level"
                        elif not total_ok:
                            code = "E_TOTAL_MISMATCH"
                            tag = "Invoice Value beyond tolerance level"
                        else:
                            code = "E_POSSIBLE_MATCH"
                            tag = "Partial mismatch"

                        exception_rows.append({
                            "Exception Code": code,
                            "Exception Tag": tag,
                            "Invoice Number": gstr2b_row.GSTR2B_InvoiceNumber_raw,
                            "GSTIN": gstr2b_row.GSTR2B_GSTIN,
                            "Supplier Name": gstr2b_row.GSTR2B_Name,
                            "Invoice Date (GSTR2B)": gstr2b_row.GSTR2B_InvoiceDate,
                            "Invoice Date (Ledger)": chosen["LED_InvoiceDate"],
                            "Date Diff": date_diff_days,
                            "Taxable (GSTR2B)": gstr2b_row.GSTR2B_Taxable,
                            "Taxable (Ledger)": chosen["LED_Taxable"],
                            "Taxable Diff": "" if (pd.isna(gstr2b_row.GSTR2B_Taxable) or pd.isna(chosen["LED_Taxable"])) else (chosen["LED_Taxable"] - gstr2b_row.GSTR2B_Taxable),
                            "IGST (GSTR2B)": gstr2b_row.GSTR2B_IGST,
                            "IGST (Ledger)": chosen["LED_IGST"],
                            "IGST Diff": "" if (pd.isna(gstr2b_row.GSTR2B_IGST) or pd.isna(chosen["LED_IGST"])) else (chosen["LED_IGST"] - gstr2b_row.GSTR2B_IGST),
                            "CGST (GSTR2B)": gstr2b_row.GSTR2B_CGST,
                            "CGST (Ledger)": chosen["LED_CGST"],
                            "CGST Diff": "" if (pd.isna(gstr2b_row.GSTR2B_CGST) or pd.isna(chosen["LED_CGST"])) else (chosen["LED_CGST"] - gstr2b_row.GSTR2B_CGST),
                            "SGST (GSTR2B)": gstr2b_row.GSTR2B_SGST,
                            "SGST (Ledger)": chosen["LED_SGST"],
                            "SGST Diff": "" if (pd.isna(gstr2b_row.GSTR2B_SGST) or pd.isna(chosen["LED_SGST"])) else (chosen["LED_SGST"] - gstr2b_row.GSTR2B_SGST),
                            "Invoice Value (GSTR2B)": gstr2b_row.GSTR2B_Total,
                            "Invoice Value (Ledger)": chosen["LED_Total"],
                            "Invoice Value Diff": "" if (pd.isna(gstr2b_row.GSTR2B_Total) or pd.isna(chosen["LED_Total"])) else (chosen["LED_Total"] - gstr2b_row.GSTR2B_Total),
                            "Remarks": tag
                        })
                        # mark consumed for the ledger row used in exception
                        led_consumed.add(chosen["LED_rowid"])
                        gstr2b_consumed.add(gstr2b_row.GSTR2B_rowid)
                else:
                    # invoice number not present in ledger -> attempt fallback matching before declaring GSTR2B Only
                    # --- FALLBACK LOGIC STARTS HERE ---
                    fallback_found = False

                    # 1) Try match by same GSTIN first (if GSTIN available)
                    if gstr2b_row.GSTR2B_GSTIN and gstr2b_row.GSTR2B_GSTIN != "":
                        candidates_gstin = led_df[led_df["LED_GSTIN"] == gstr2b_row.GSTR2B_GSTIN]
                        # exclude ledger rows already consumed
                        if not candidates_gstin.empty:
                            for _, led_row in candidates_gstin.iterrows():
                                if led_row["LED_rowid"] in led_consumed:
                                    continue
                                # check date within tolerance
                                date_ok = False
                                if gstr2b_row.GSTR2B_InvoiceDate is not None and led_row["LED_InvoiceDate"] is not None:
                                    date_diff = abs((gstr2b_row.GSTR2B_InvoiceDate - led_row["LED_InvoiceDate"]).days)
                                    if date_diff <= date_tolerance_days:
                                        date_ok = True
                                # amounts checks
                                taxable_ok = True
                                if pd.isna(gstr2b_row.GSTR2B_Taxable) or pd.isna(led_row["LED_Taxable"]):
                                    taxable_ok = False
                                else:
                                    if abs(gstr2b_row.GSTR2B_Taxable - led_row["LED_Taxable"]) > tol_taxable:
                                        taxable_ok = False

                                # IGST
                                igst_ok = True
                                if not (pd.isna(gstr2b_row.GSTR2B_IGST) or pd.isna(led_row["LED_IGST"])):
                                    if abs(gstr2b_row.GSTR2B_IGST - led_row["LED_IGST"]) > tol_igst:
                                        igst_ok = False
                                else:
                                    if pd.isna(gstr2b_row.GSTR2B_IGST) != pd.isna(led_row["LED_IGST"]):
                                        igst_ok = False

                                # CGST
                                cgst_ok = True
                                if not (pd.isna(gstr2b_row.GSTR2B_CGST) or pd.isna(led_row["LED_CGST"])):
                                    if abs(gstr2b_row.GSTR2B_CGST - led_row["LED_CGST"]) > tol_cgst:
                                        cgst_ok = False
                                else:
                                    if pd.isna(gstr2b_row.GSTR2B_CGST) != pd.isna(led_row["LED_CGST"]):
                                        cgst_ok = False

                                # SGST
                                sgst_ok = True
                                if not (pd.isna(gstr2b_row.GSTR2B_SGST) or pd.isna(led_row["LED_SGST"])):
                                    if abs(gstr2b_row.GSTR2B_SGST - led_row["LED_SGST"]) > tol_sgst:
                                        sgst_ok = False
                                else:
                                    if pd.isna(gstr2b_row.GSTR2B_SGST) != pd.isna(led_row["LED_SGST"]):
                                        sgst_ok = False

                                # total
                                total_ok = True
                                if pd.isna(gstr2b_row.GSTR2B_Total) or pd.isna(led_row["LED_Total"]):
                                    total_ok = False
                                else:
                                    if abs(gstr2b_row.GSTR2B_Total - led_row["LED_Total"]) > tol_total:
                                        total_ok = False

                                # if everything else matches within tolerances -> create Invoice Number mismatch exception
                                if date_ok and taxable_ok and igst_ok and cgst_ok and sgst_ok and total_ok:
                                    exception_rows.append({
                                        "Exception Code": "E_INVOICE_NUMBER_MISMATCH",
                                        "Exception Tag": "Everything matches except Invoice Number",
                                        "Invoice Number (GSTR2B)": gstr2b_row.GSTR2B_InvoiceNumber_raw,
                                        "Invoice Number (Ledger)": led_row["LED_InvoiceNumber_raw"],
                                        "GSTIN": gstr2b_row.GSTR2B_GSTIN,
                                        "Supplier Name": gstr2b_row.GSTR2B_Name,
                                        "Invoice Date (GSTR2B)": gstr2b_row.GSTR2B_InvoiceDate,
                                        "Invoice Date (Ledger)": led_row["LED_InvoiceDate"],
                                        "Date Diff": abs((gstr2b_row.GSTR2B_InvoiceDate - led_row["LED_InvoiceDate"]).days) if (gstr2b_row.GSTR2B_InvoiceDate and led_row["LED_InvoiceDate"]) else "",
                                        "Taxable (GSTR2B)": gstr2b_row.GSTR2B_Taxable,
                                        "Taxable (Ledger)": led_row["LED_Taxable"],
                                        "Taxable Diff": "" if (pd.isna(gstr2b_row.GSTR2B_Taxable) or pd.isna(led_row["LED_Taxable"])) else (led_row["LED_Taxable"] - gstr2b_row.GSTR2B_Taxable),
                                        "IGST (GSTR2B)": gstr2b_row.GSTR2B_IGST,
                                        "IGST (Ledger)": led_row["LED_IGST"],
                                        "CGST (GSTR2B)": gstr2b_row.GSTR2B_CGST,
                                        "CGST (Ledger)": led_row["LED_CGST"],
                                        "SGST (GSTR2B)": gstr2b_row.GSTR2B_SGST,
                                        "SGST (Ledger)": led_row["LED_SGST"],
                                        "Invoice Value (GSTR2B)": gstr2b_row.GSTR2B_Total,
                                        "Invoice Value (Ledger)": led_row["LED_Total"],
                                        "Invoice Value Diff": "" if (pd.isna(gstr2b_row.GSTR2B_Total) or pd.isna(led_row["LED_Total"])) else (led_row["LED_Total"] - gstr2b_row.GSTR2B_Total),
                                        "Remarks": "Invoice numbers differ but all other fields match within tolerance"
                                    })
                                    led_consumed.add(led_row["LED_rowid"])
                                    gstr2b_consumed.add(gstr2b_row.GSTR2B_rowid)
                                    fallback_found = True
                                    break

                    # 2) If not found by same GSTIN, try matching by Date & amounts (GSTIN different)
                    if (not fallback_found):
                        # look for ledger rows not consumed and where dates within tolerance
                        candidates_date = led_df[led_df["LED_rowid"].apply(lambda x: x not in led_consumed)]
                        # iterate
                        for _, led_row in candidates_date.iterrows():
                            # require both dates present
                            if gstr2b_row.GSTR2B_InvoiceDate is None or led_row["LED_InvoiceDate"] is None:
                                continue
                            date_diff = abs((gstr2b_row.GSTR2B_InvoiceDate - led_row["LED_InvoiceDate"]).days)
                            if date_diff > date_tolerance_days:
                                continue
                            # now compare amounts
                            taxable_ok = True
                            if pd.isna(gstr2b_row.GSTR2B_Taxable) or pd.isna(led_row["LED_Taxable"]):
                                taxable_ok = False
                            else:
                                if abs(gstr2b_row.GSTR2B_Taxable - led_row["LED_Taxable"]) > tol_taxable:
                                    taxable_ok = False

                            igst_ok = True
                            if not (pd.isna(gstr2b_row.GSTR2B_IGST) or pd.isna(led_row["LED_IGST"])):
                                if abs(gstr2b_row.GSTR2B_IGST - led_row["LED_IGST"]) > tol_igst:
                                    igst_ok = False
                            else:
                                if pd.isna(gstr2b_row.GSTR2B_IGST) != pd.isna(led_row["LED_IGST"]):
                                    igst_ok = False

                            cgst_ok = True
                            if not (pd.isna(gstr2b_row.GSTR2B_CGST) or pd.isna(led_row["LED_CGST"])):
                                if abs(gstr2b_row.GSTR2B_CGST - led_row["LED_CGST"]) > tol_cgst:
                                    cgst_ok = False
                            else:
                                if pd.isna(gstr2b_row.GSTR2B_CGST) != pd.isna(led_row["LED_CGST"]):
                                    cgst_ok = False

                            sgst_ok = True
                            if not (pd.isna(gstr2b_row.GSTR2B_SGST) or pd.isna(led_row["LED_SGST"])):
                                if abs(gstr2b_row.GSTR2B_SGST - led_row["LED_SGST"]) > tol_sgst:
                                    sgst_ok = False
                            else:
                                if pd.isna(gstr2b_row.GSTR2B_SGST) != pd.isna(led_row["LED_SGST"]):
                                    sgst_ok = False

                            total_ok = True
                            if pd.isna(gstr2b_row.GSTR2B_Total) or pd.isna(led_row["LED_Total"]):
                                total_ok = False
                            else:
                                if abs(gstr2b_row.GSTR2B_Total - led_row["LED_Total"]) > tol_total:
                                    total_ok = False

                            if taxable_ok and igst_ok and cgst_ok and sgst_ok and total_ok:
                                # Everything matches except invoice number and GSTIN (because GSTIN didn't match earlier)
                                exception_rows.append({
                                    "Exception Code": "E_INVOICE_AND_GSTIN_MISMATCH",
                                    "Exception Tag": "Everything matches except Invoice Number and GSTIN",
                                    "Invoice Number (GSTR2B)": gstr2b_row.GSTR2B_InvoiceNumber_raw,
                                    "Invoice Number (Ledger)": led_row["LED_InvoiceNumber_raw"],
                                    "GSTIN (GSTR2B)": gstr2b_row.GSTR2B_GSTIN,
                                    "GSTIN (Ledger)": led_row["LED_GSTIN"],
                                    "Supplier Name": gstr2b_row.GSTR2B_Name,
                                    "Invoice Date (GSTR2B)": gstr2b_row.GSTR2B_InvoiceDate,
                                    "Invoice Date (Ledger)": led_row["LED_InvoiceDate"],
                                    "Date Diff": date_diff,
                                    "Taxable (GSTR2B)": gstr2b_row.GSTR2B_Taxable,
                                    "Taxable (Ledger)": led_row["LED_Taxable"],
                                    "IGST (GSTR2B)": gstr2b_row.GSTR2B_IGST,
                                    "IGST (Ledger)": led_row["LED_IGST"],
                                    "CGST (GSTR2B)": gstr2b_row.GSTR2B_CGST,
                                    "CGST (Ledger)": led_row["LED_CGST"],
                                    "SGST (GSTR2B)": gstr2b_row.GSTR2B_SGST,
                                    "SGST (Ledger)": led_row["LED_SGST"],
                                    "Invoice Value (GSTR2B)": gstr2b_row.GSTR2B_Total,
                                    "Invoice Value (Ledger)": led_row["LED_Total"],
                                    "Invoice Value Diff": "" if (pd.isna(gstr2b_row.GSTR2B_Total) or pd.isna(led_row["LED_Total"])) else (led_row["LED_Total"] - gstr2b_row.GSTR2B_Total),
                                    "Remarks": "Invoice number and GSTIN differ but dates and amounts match within tolerance"
                                })
                                led_consumed.add(led_row["LED_rowid"])
                                gstr2b_consumed.add(gstr2b_row.GSTR2B_rowid)
                                fallback_found = True
                                break

                    # 3) if no fallback match -> truly GSTR2B Only
                    if (not fallback_found):
                        gstr2b_only_rows.append({
                            "Invoice Number": gstr2b_row.GSTR2B_InvoiceNumber_raw,
                            "GSTIN": gstr2b_row.GSTR2B_GSTIN,
                            "Supplier Name": gstr2b_row.GSTR2B_Name,
                            "Invoice Date": gstr2b_row.GSTR2B_InvoiceDate,
                            "Taxable": gstr2b_row.GSTR2B_Taxable,
                            "IGST": gstr2b_row.GSTR2B_IGST,
                            "CGST": gstr2b_row.GSTR2B_CGST,
                            "SGST": gstr2b_row.GSTR2B_SGST,
                            "Invoice Value": gstr2b_row.GSTR2B_Total
                        })

            # After processing GSTR2B, detect ledger-only rows
            for _, led in led_df.iterrows():
                # skip consumed ledger rows (matched or used in exceptions)
                if led["LED_rowid"] in led_consumed:
                    continue
                if led["LED_InvoiceNumber"] not in gstr2b_number_set or led["LED_InvoiceNumber"] == "":
                    books_only_rows.append({
                        "Invoice Number": led["LED_InvoiceNumber_raw"],
                        "GSTIN": led["LED_GSTIN"],
                        "Supplier Name": led["LED_Name"],
                        "Invoice Date": led["LED_InvoiceDate"],
                        "Taxable": led["LED_Taxable"],
                        "IGST": led["LED_IGST"],
                        "CGST": led["LED_CGST"],
                        "SGST": led["LED_SGST"],
                        "Invoice Value": led["LED_Total"]
                    })
                else:
                    # If invoice numbers match but ledger row not consumed, still include as Books Only
                    if led["LED_rowid"] not in led_consumed:
                        books_only_rows.append({
                            "Invoice Number": led["LED_InvoiceNumber_raw"],
                            "GSTIN": led["LED_GSTIN"],
                            "Supplier Name": led["LED_Name"],
                            "Invoice Date": led["LED_InvoiceDate"],
                            "Taxable": led["LED_Taxable"],
                            "IGST": led["LED_IGST"],
                            "CGST": led["LED_CGST"],
                            "SGST": led["LED_SGST"],
                            "Invoice Value": led["LED_Total"]
                        })

            # Add duplicates to exception_rows
            for _, row in led_dup_groups.iterrows():
                exception_rows.append({
                    "Exception Code": "E_DUPLICATE_LEDGER_ENTRY",
                    "Exception Tag": "Duplicate entry in Ledger – same Invoice & GSTIN recorded multiple times",
                    "Invoice Number": row["LED_InvoiceNumber"],
                    "GSTIN": row["LED_GSTIN"],
                    "Supplier Name": "",
                    "Invoice Date (GSTR2B)": "",
                    "Invoice Date (Ledger)": "",
                    "Date Diff": "",
                    "Taxable (GSTR2B)": "",
                    "Taxable (Ledger)": "",
                    "Taxable Diff": "",
                    "IGST (GSTR2B)": "",
                    "IGST (Ledger)": "",
                    "IGST Diff": "",
                    "CGST (GSTR2B)": "",
                    "CGST (Ledger)": "",
                    "CGST Diff": "",
                    "SGST (GSTR2B)": "",
                    "SGST (Ledger)": "",
                    "SGST Diff": "",
                    "Invoice Value (GSTR2B)": "",
                    "Invoice Value (Ledger)": "",
                    "Invoice Value Diff": "",
                    "Remarks": "Duplicate ledger entries"
                })
            for _, row in gstr2b_dup_groups.iterrows():
                exception_rows.append({
                    "Exception Code": "E_DUPLICATE_GSTR2B_ENTRY",
                    "Exception Tag": "Duplicate entry in GSTR2B – same Invoice & GSTIN recorded multiple times",
                    "Invoice Number": row["GSTR2B_InvoiceNumber"],
                    "GSTIN": row["GSTR2B_GSTIN"],
                    "Supplier Name": "",
                    "Invoice Date (GSTR2B)": "",
                    "Invoice Date (Ledger)": "",
                    "Date Diff": "",
                    "Taxable (GSTR2B)": "",
                    "Taxable (Ledger)": "",
                    "Taxable Diff": "",
                    "IGST (GSTR2B)": "",
                    "IGST (Ledger)": "",
                    "IGST Diff": "",
                    "CGST (GSTR2B)": "",
                    "CGST (Ledger)": "",
                    "CGST Diff": "",
                    "SGST (GSTR2B)": "",
                    "SGST (Ledger)": "",
                    "SGST Diff": "",
                    "Invoice Value (GSTR2B)": "",
                    "Invoice Value (Ledger)": "",
                    "Invoice Value Diff": "",
                    "Remarks": "Duplicate GSTR2B entries"
                })

            # Build summary numbers
            matched_count = len(matched_rows)
            gstr2b_only_count = len(gstr2b_only_rows)
            books_only_count = len(books_only_rows)
            exceptions_count = len(exception_rows)
            total_gstr2b = len(gstr2b_df)
            total_ledger = len(led_df)

            st.success("Reconciliation logic completed. Preparing Excel output...")

            # Create Excel workbook with openpyxl and insert formulas dynamic
            wb = Workbook()
            # Remove default sheet
            default_sheet = wb.active
            wb.remove(default_sheet)

            # Utility: add a styled header row at row 1
            def add_sheet_with_headers(ws, headers):
                # add headers at row 1
                ws.append(headers)
                # style header row (row 1)
                hdr_row = 1
                for col_idx, header in enumerate(headers, start=1):
                    cell = ws.cell(row=hdr_row, column=col_idx)
                    cell.font = Font(bold=True, color="FFFFFF")
                    cell.fill = PatternFill(start_color="305496", end_color="305496", fill_type="solid")
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                    thin = Side(border_style="thin", color="000000")
                    cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)
                # freeze panes so header row stays
                ws.freeze_panes = "A2"
                return hdr_row + 1  # first data row index

            # Matched_Data sheet
            matched_headers = [
                "Invoice Number","GSTIN of Supplier","Legal/Trade Name",
                "Invoice Date (GSTR2B)","Invoice Date (Ledger)","Date Difference (Days)",
                "Taxable (GSTR2B)","Taxable (Ledger)","Taxable Diff",
                "IGST (GSTR2B)","IGST (Ledger)","IGST Diff",
                "CGST (GSTR2B)","CGST (Ledger)","CGST Diff",
                "SGST (GSTR2B)","SGST (Ledger)","SGST Diff",
                "Invoice Value (GSTR2B)","Invoice Value (Ledger)","Invoice Value Diff"
            ]
            ws_matched = wb.create_sheet("Matched_Data")
            first_data_row = add_sheet_with_headers(ws_matched, matched_headers)
            row_idx = first_data_row
            # write matched rows; differences as formulas referencing columns in same row
            for r in matched_rows:
                ws_matched.cell(row=row_idx, column=1, value=r["Invoice Number"])
                ws_matched.cell(row=row_idx, column=2, value=r["GSTIN"])
                ws_matched.cell(row=row_idx, column=3, value=r["Supplier Name"])
                # Dates: write as ISO strings; Excel will interpret
                d_gstr2b = r["Invoice Date (GSTR2B)"]
                d_led = r["Invoice Date (Ledger)"]
                ws_matched.cell(row=row_idx, column=4, value=d_gstr2b.strftime("%d-%m-%Y") if d_gstr2b else "")
                ws_matched.cell(row=row_idx, column=5, value=d_led.strftime("%d-%m-%Y") if d_led else "")
                # Date diff formula: =ABS(E{row_idx}-D{row_idx})
                col_D = get_column_letter(4)
                col_E = get_column_letter(5)
                ws_matched.cell(row=row_idx, column=6, value=f"=ABS({col_E}{row_idx}-{col_D}{row_idx})")

                # Taxable GSTR2B and ledger
                ws_matched.cell(row=row_idx, column=7, value=r["Taxable (GSTR2B)"])
                ws_matched.cell(row=row_idx, column=8, value=r["Taxable (Ledger)"])
                # Taxable diff formula = H - G
                col_G = get_column_letter(7)
                col_H = get_column_letter(8)
                ws_matched.cell(row=row_idx, column=9, value=f"={col_H}{row_idx}-{col_G}{row_idx}")

                # IGST
                ws_matched.cell(row=row_idx, column=10, value=r["IGST (GSTR2B)"])
                ws_matched.cell(row=row_idx, column=11, value=r["IGST (Ledger)"])
                col_J = get_column_letter(10)
                col_K = get_column_letter(11)
                ws_matched.cell(row=row_idx, column=12, value=f"={col_K}{row_idx}-{col_J}{row_idx}")

                # CGST
                ws_matched.cell(row=row_idx, column=13, value=r["CGST (GSTR2B)"])
                ws_matched.cell(row=row_idx, column=14, value=r["CGST (Ledger)"])
                col_M = get_column_letter(13)
                col_N = get_column_letter(14)
                ws_matched.cell(row=row_idx, column=15, value=f"={col_N}{row_idx}-{col_M}{row_idx}")

                # SGST
                ws_matched.cell(row=row_idx, column=16, value=r["SGST (GSTR2B)"])
                ws_matched.cell(row=row_idx, column=17, value=r["SGST (Ledger)"])
                col_P = get_column_letter(16)
                col_Q = get_column_letter(17)
                ws_matched.cell(row=row_idx, column=18, value=f"={col_Q}{row_idx}-{col_P}{row_idx}")

                # Invoice totals
                ws_matched.cell(row=row_idx, column=19, value=r["Invoice Value (GSTR2B)"])
                ws_matched.cell(row=row_idx, column=20, value=r["Invoice Value (Ledger)"])
                col_S = get_column_letter(19)
                col_T = get_column_letter(20)
                ws_matched.cell(row=row_idx, column=21, value=f"={col_T}{row_idx}-{col_S}{row_idx}")

                row_idx += 1

            # Format numeric columns for matched sheet
            try:
                from openpyxl.styles.numbers import FORMAT_CURRENCY_INR_SIMPLE
            except Exception:
                # fallback format string for Indian Rupee with 2 decimals and thousand separators
                FORMAT_CURRENCY_INR_SIMPLE = '₹#,##0.00'
            usd_cols = [7,8,10,11,13,14,16,17,19,20]  # numeric value columns
            for r in range(first_data_row, row_idx):
                for c in usd_cols:
                    cell = ws_matched.cell(row=r, column=c)
                    if cell.value is not None:
                        try:
                            cell.number_format = FORMAT_CURRENCY_INR_SIMPLE
                        except:
                            pass

            # Data_in_GSTR2B_Only sheet
            gstr2b_only_headers = ["Invoice Number","GSTIN of Supplier","Legal/Trade Name","Invoice Date","Taxable Value","IGST","CGST","SGST","Invoice Value"]
            ws_gstr2b_only = wb.create_sheet("Data_in_GSTR2B_Only")
            first_data_row_gstr2b = add_sheet_with_headers(ws_gstr2b_only, gstr2b_only_headers)
            r = first_data_row_gstr2b
            for row in gstr2b_only_rows:
                ws_gstr2b_only.cell(row=r, column=1, value=row["Invoice Number"])
                ws_gstr2b_only.cell(row=r, column=2, value=row["GSTIN"])
                ws_gstr2b_only.cell(row=r, column=3, value=row["Supplier Name"])
                d = row["Invoice Date"]
                ws_gstr2b_only.cell(row=r, column=4, value=d.strftime("%d-%m-%Y") if d else "")
                ws_gstr2b_only.cell(row=r, column=5, value=row["Taxable"])
                ws_gstr2b_only.cell(row=r, column=6, value=row["IGST"])
                ws_gstr2b_only.cell(row=r, column=7, value=row["CGST"])
                ws_gstr2b_only.cell(row=r, column=8, value=row["SGST"])
                ws_gstr2b_only.cell(row=r, column=9, value=row["Invoice Value"])
                r += 1

            # Data_in_Ledger_Only sheet
            books_only_headers = ["Invoice Number","GSTIN of Supplier","Legal/Trade Name","Invoice Date","Taxable Value","IGST","CGST","SGST","Invoice Value"]
            ws_books_only = wb.create_sheet("Data_in_Ledger_Only")
            first_data_row_books = add_sheet_with_headers(ws_books_only, books_only_headers)
            r = first_data_row_books
            for row in books_only_rows:
                ws_books_only.cell(row=r, column=1, value=row["Invoice Number"])
                ws_books_only.cell(row=r, column=2, value=row["GSTIN"])
                ws_books_only.cell(row=r, column=3, value=row["Supplier Name"])
                d = row["Invoice Date"]
                ws_books_only.cell(row=r, column=4, value=d.strftime("%d-%m-%Y") if d else "")
                ws_books_only.cell(row=r, column=5, value=row["Taxable"])
                ws_books_only.cell(row=r, column=6, value=row["IGST"])
                ws_books_only.cell(row=r, column=7, value=row["CGST"])
                ws_books_only.cell(row=r, column=8, value=row["SGST"])
                ws_books_only.cell(row=r, column=9, value=row["Invoice Value"])
                r += 1

            # Exception_Report sheet
            ex_headers = [
                "Exception Code","Exception Tag","Invoice Number","GSTIN","Legal/Trade Name",
                "Invoice Date (GSTR2B)","Invoice Date (Ledger)","Date Difference (Days)",
                "Taxable Value (GSTR2B)","Taxable Value (Ledger)","Taxable Diff",
                "IGST (GSTR2B)","IGST (Ledger)","IGST Diff",
                "CGST (GSTR2B)","CGST (Ledger)","CGST Diff",
                "SGST (GSTR2B)","SGST (Ledger)","SGST Diff",
                "Invoice Value (GSTR2B)","Invoice Value (Ledger)","Invoice Value Diff",
                "Remarks"
            ]
            ws_ex = wb.create_sheet("Exception_Report")
            first_ex_row = add_sheet_with_headers(ws_ex, ex_headers)
            r = first_ex_row
            for er in exception_rows:
                ws_ex.cell(row=r, column=1, value=er.get("Exception Code",""))
                ws_ex.cell(row=r, column=2, value=er.get("Exception Tag",""))
                ws_ex.cell(row=r, column=3, value=er.get("Invoice Number",""))
                ws_ex.cell(row=r, column=4, value=er.get("GSTIN",""))
                ws_ex.cell(row=r, column=5, value=er.get("Supplier Name",""))
                d_gstr2b = er.get("Invoice Date (GSTR2B)")
                d_led = er.get("Invoice Date (Ledger)")
                ws_ex.cell(row=r, column=6, value=d_gstr2b.strftime("%d-%m-%Y") if (d_gstr2b and not pd.isna(d_gstr2b)) else "")
                ws_ex.cell(row=r, column=7, value=d_led.strftime("%d-%m-%Y") if (d_led and not pd.isna(d_led)) else "")
                # date diff formula = ABS(G{r}-F{r})
                colF = get_column_letter(6)
                colG = get_column_letter(7)
                ws_ex.cell(row=r, column=8, value=f"=ABS({colG}{r}-{colF}{r})")

                # taxable GSTR2B/book values
                ws_ex.cell(row=r, column=9, value=er.get("Taxable (GSTR2B)",""))
                ws_ex.cell(row=r, column=10, value=er.get("Taxable (Ledger)",""))
                colI = get_column_letter(9); colJ = get_column_letter(10)
                ws_ex.cell(row=r, column=11, value=f"={colJ}{r}-{colI}{r}")

                # IGST
                ws_ex.cell(row=r, column=12, value=er.get("IGST (GSTR2B)",""))
                ws_ex.cell(row=r, column=13, value=er.get("IGST (Ledger)",""))
                colL = get_column_letter(12); colM = get_column_letter(13)
                ws_ex.cell(row=r, column=14, value=f"={colM}{r}-{colL}{r}")

                # CGST
                ws_ex.cell(row=r, column=15, value=er.get("CGST (GSTR2B)",""))
                ws_ex.cell(row=r, column=16, value=er.get("CGST (Ledger)",""))
                colO = get_column_letter(15); colP = get_column_letter(16)
                ws_ex.cell(row=r, column=17, value=f"={colP}{r}-{colO}{r}")

                # SGST
                ws_ex.cell(row=r, column=18, value=er.get("SGST (GSTR2B)",""))
                ws_ex.cell(row=r, column=19, value=er.get("SGST (Ledger)",""))
                colQ = get_column_letter(18); colR = get_column_letter(19)
                ws_ex.cell(row=r, column=20, value=f"={colR}{r}-{colQ}{r}")

                # totals
                ws_ex.cell(row=r, column=21, value=er.get("Invoice Value (GSTR2B)",""))
                ws_ex.cell(row=r, column=22, value=er.get("Invoice Value (Ledger)",""))
                colU = get_column_letter(21); colV = get_column_letter(22)
                ws_ex.cell(row=r, column=23, value=f"={colV}{r}-{colU}{r}")

                ws_ex.cell(row=r, column=24, value=er.get("Remarks",""))
                r += 1

            # Audit_Trial sheet (last)
            ws_audit = wb.create_sheet("Audit_Trial")
            headers = [
                "Run_ID","Start_IST","End_IST","Duration_Seconds","User_ID","Device_ID",
                "GSTR2B_File_Name","GSTR2B_File_SHA256","Ledger_File_Name","Ledger_File_SHA256",
                "Date_Tolerance_Days","Taxable_Tolerance_₹","IGST_Tolerance_₹","CGST_Tolerance_₹","SGST_Tolerance_₹","Invoice_Value_Tolerance_₹",
                "Total_GSTR2B_Processed","Total_Ledger_Rows","Matched_Count","GSTR2B_Only_Count","Ledger_Only_Count","Exception_Count",
                "Output_File_Name"
            ]
            run_id = str(uuid.uuid4())
            end_run_time = datetime.utcnow()
            duration = (end_run_time - start_run_time).total_seconds()
            ist_delta = timedelta(hours=5, minutes=30)
            start_ist = (start_run_time + ist_delta).strftime('%Y-%m-%d %H:%M:%S')
            end_ist = (end_run_time + ist_delta).strftime('%Y-%m-%d %H:%M:%S')
            user_id = st.session_state.get("user_id","")
            dev_id = os.getenv("COMPUTERNAME") or os.getenv("HOSTNAME") or str(uuid.uuid4())
            output_filename = f"GSTR2B_Ledger_Reconciliation_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
            values = [
                run_id, start_ist, end_ist, duration, user_id, dev_id,
                gstr2b_file.name, gstr2b_hash, ledger_file.name, ledger_hash,
                date_tolerance_days, tol_taxable, tol_igst, tol_cgst, tol_sgst, tol_total,
                total_gstr2b, total_ledger, matched_count, gstr2b_only_count, books_only_count, exceptions_count,
                output_filename
            ]

            for i, (header, value) in enumerate(zip(headers, values), start=1):
                ws_audit.cell(row=i, column=1, value=header)
                ws_audit.cell(row=i, column=2, value=value)

            # Auto-fit columns
            for col in ws_audit.columns:
                max_length = 0
                column = col[0].column_letter # Get the column name
                for cell in col:
                    try: # Necessary to avoid error on empty cells
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                adjusted_width = (max_length + 2)
                ws_audit.column_dimensions[column].width = adjusted_width

            # protect audit sheet with password
            ws_audit.protection.sheet = True
            ws_audit.protection.set_password("Alliswell")

            # Finalize workbook save to bytes
            st.info("Finalizing and preparing download...")
            buffer = io.BytesIO()
            wb.save(buffer)
            buffer.seek(0)
            in_memory = buffer.getvalue()

            st.success("Reconciliation report ready.")
            st.write(f"Matched: {matched_count}, GSTR2B only: {gstr2b_only_count}, Ledger only: {books_only_count}, Exceptions: {exceptions_count}")
            st.download_button("Download Reconciliation Excel", data=in_memory, file_name=output_filename, mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


# allow module to be run standalone
if __name__ == "__main__":
    run_gstr2b_ledger_reco()