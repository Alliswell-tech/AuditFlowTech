# AuditflowBooks.py
# invoice_ledger_reco_final.py (wrapped for multipage)
import streamlit as st
import pandas as pd
import numpy as np
import io, os, uuid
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
# Helper utilities (keep at module level so pages can import them)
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
def run_invoice_ledger_reco():
    # page config (safe inside this function when used as a multipage page caller)
    # st.set_page_config(page_title="Audit Flow", page_icon="📚", layout="wide")
    st.title("📚 Audit Flow - Invoice and Purchase Ledger reconciliation")

    ################################################################################
    # UI Inputs
    ################################################################################
    # Sidebar for creator information
    with st.sidebar:
        st.header("Created by")
        st.write("**Nandeesh**")
        st.write("**Akanksha Gupta**")

    st.markdown("Upload the two Excel files (Purchase_Invoices.xlsx from Phase1 and filled Purchase_Ledger.xlsx).")
    # Create two columns for inputs and outputs
    col1, col2 = st.columns(2)

    with col1:
        st.subheader("Inputs")
        invoices_file = st.file_uploader("Purchase_Invoices.xlsx", type=["xlsx","xls"], key="inv")
        ledger_file = st.file_uploader("Purchase_Ledger.xlsx", type=["xlsx","xls"], key="led")
        st.text("Set per-field tolerances (absolute amounts).")
        date_tolerance_days = st.number_input("Invoice Date tolerance (days)", min_value=0, value=0, step=1)
        tol_taxable = st.number_input("Taxable Value tolerance (₹)", min_value=0.0, value=0.0, step=1.0)
        tol_igst = st.number_input("IGST tolerance (₹)", min_value=0.0, value=0.0, step=1.0)
        tol_cgst = st.number_input("CGST tolerance (₹)", min_value=0.0, value=0.0, step=1.0)
        tol_sgst = st.number_input("SGST tolerance (₹)", min_value=0.0, value=0.0, step=1.0)
        tol_total = st.number_input("Invoice Total tolerance (₹)", min_value=0.0, value=0.0, step=1.0)
        st.text_input("User ID (optional) — enter auditor/company GSTIN or name", key="user_id")
        run_btn = st.button("Run Reconciliation")

    ################################################################################
    # Main processing
    ################################################################################
    with col2:
        st.subheader("Reconciliation Results")
        if run_btn:
            start_run_time = datetime.utcnow()
            # --- guard: require both files ---
            if invoices_file is None or ledger_file is None:
                st.error("Both files are required.")
                st.stop()

            # --- read files & hashes ---
            invoices_bytes = invoices_file.read()
            ledger_bytes = ledger_file.read()
            invoices_hash = sha256_bytes(invoices_bytes)
            ledger_hash = sha256_bytes(ledger_bytes)

            st.info("Loading files...")
            try:
                inv_raw = pd.read_excel(io.BytesIO(invoices_bytes), engine="openpyxl")
            except Exception as e:
                st.error(f"Cannot read Purchase_Invoices.xlsx: {e}")
                st.stop()

            try:
                led_raw, led_header_row = read_ledger_detect_header(ledger_bytes)
            except Exception as e:
                st.error(f"Cannot read Purchase_Ledger.xlsx: {e}")
                st.stop()

            st.info("Normalizing and mapping columns...")

            # Standardize column keys
            inv_raw.columns = [str(c).strip() for c in inv_raw.columns]
            led_raw.columns = [str(c).strip() for c in led_raw.columns]

            # Map invoice columns (expected from Phase 1)
            # We'll try common names, else pick approximate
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

            # Invoice mapping
            inv_cols = list(inv_raw.columns)
            INV_COL_invoice_no = map_column(inv_cols, ["InvoiceNumber", "Invoice Number", "Invoice No", "InvNo"])
            INV_COL_gstin = map_column(inv_cols, ["GSTIN", "Supplier GSTIN", "GSTIN of Supplier", "SupplierGSTIN"])
            INV_COL_name = map_column(inv_cols, ["Name", "Supplier Name", "Legal Name", "Legal/Trade Name", "SupplierName"])
            INV_COL_date = map_column(inv_cols, ["InvoiceDate", "Invoice Date", "Date"])
            INV_COL_taxable = map_column(inv_cols, ["TaxableValue", "Taxable Value", "Taxable Amount"])
            INV_COL_igst = map_column(inv_cols, ["IGST","IGST Amount","IGSTValue"])
            INV_COL_cgst = map_column(inv_cols, ["CGST","CGST Amount","CGSTValue"])
            INV_COL_sgst = map_column(inv_cols, ["SGST","SGST Amount","SGSTValue"])
            INV_COL_total = map_column(inv_cols, ["TotalInvoiceValue","Invoice Value","InvoiceValue","Total"])
            INV_COL_gstin_status = map_column(inv_cols, ["GSTIN_Status","GSTIN Status","GSTIN Status (api)","GSTIN Status (status)","GSTINStatus"])
            INV_COL_cancellation_date = map_column(inv_cols, ["Cancellation_Date", "Cancellation Date"])

            # Ledger mapping
            led_cols = list(led_raw.columns)
            LED_COL_invoice_no = map_column(led_cols, ["Invoice Number","InvoiceNumber","Invoice No","InvNo"])
            LED_COL_gstin = map_column(led_cols, ["GSTIN","SupplierGSTIN","Supplier GSTIN","GSTIN (Supplier)","GSTIN of Supplier"])
            LED_COL_name = map_column(led_cols, ["Legal/Trade Name","Supplier Name","SupplierName","Name"])
            LED_COL_date = map_column(led_cols, ["Date","Invoice Date","InvoiceDate"])
            LED_COL_taxable = map_column(led_cols, ["Taxable Value","TaxableValue","Taxable Amount","Taxable"])
            LED_COL_igst = map_column(led_cols, ["IGST","IGST Amount","IGSTValue"])
            LED_COL_cgst = map_column(led_cols, ["CGST","CGST Amount","CGSTValue"])
            LED_COL_sgst = map_column(led_cols, ["SGST","SGST Amount","SGSTValue"])
            LED_COL_total = map_column(led_cols, ["Invoice Value","InvoiceValue","Total","TotalInvoiceValue"])

            # Basic existence checks
            missing_inv_cols = []
            if INV_COL_invoice_no is None:
                missing_inv_cols.append("InvoiceNumber")
            if INV_COL_gstin is None:
                missing_inv_cols.append("GSTIN")
            if INV_COL_date is None:
                missing_inv_cols.append("InvoiceDate")
            if INV_COL_taxable is None:
                missing_inv_cols.append("TaxableValue")
            if INV_COL_total is None:
                missing_inv_cols.append("TotalInvoiceValue")
            if missing_inv_cols:
                st.error(f"Purchase_Invoices.xlsx missing expected columns (or differently named): {missing_inv_cols}")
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
            inv_df = pd.DataFrame()
            inv_df["INV_rowid"] = ["INV_"+str(i+1) for i in range(len(inv_raw))]
            inv_df["INV_InvoiceNumber_raw"] = inv_raw[INV_COL_invoice_no].astype(str)
            inv_df["INV_InvoiceNumber"] = inv_df["INV_InvoiceNumber_raw"].apply(normalize_invoice_no)
            inv_df["INV_GSTIN_raw"] = inv_raw[INV_COL_gstin].astype(str)
            inv_df["INV_GSTIN"] = inv_df["INV_GSTIN_raw"].apply(normalize_gstin)
            inv_df["INV_Name"] = inv_raw[INV_COL_name].astype(str) if INV_COL_name else ""
            inv_df["INV_InvoiceDate_raw"] = inv_raw[INV_COL_date]
            inv_df["INV_InvoiceDate"] = inv_df["INV_InvoiceDate_raw"].apply(parse_date_indian)
            inv_df["INV_Taxable"] = inv_raw[INV_COL_taxable].apply(to_float_safe)
            inv_df["INV_IGST"] = inv_raw[INV_COL_igst].apply(to_float_safe) if INV_COL_igst else np.nan
            inv_df["INV_CGST"] = inv_raw[INV_COL_cgst].apply(to_float_safe) if INV_COL_cgst else np.nan
            inv_df["INV_SGST"] = inv_raw[INV_COL_sgst].apply(to_float_safe) if INV_COL_sgst else np.nan
            inv_df["INV_Total"] = inv_raw[INV_COL_total].apply(to_float_safe)
            inv_df["INV_FileName"] = inv_raw[INV_COL_invoice_no].astype(str)  # placeholder if no file name

            inv_df["INV_GSTIN_Status"] = inv_raw[INV_COL_gstin_status].astype(str) if INV_COL_gstin_status else ""
            inv_df["INV_Cancellation_Date"] = inv_raw[INV_COL_cancellation_date] if INV_COL_cancellation_date else ""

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
            inv_number_set = set(inv_df["INV_InvoiceNumber"].fillna("").tolist())
            led_number_set = set(led_df["LED_InvoiceNumber"].fillna("").tolist())

            # duplicates detection
            # duplicates within ledger by (invoice no + gstin)
            led_dup_groups = led_df.groupby(["LED_InvoiceNumber","LED_GSTIN"]).size().reset_index(name="count")
            led_dup_groups = led_dup_groups[led_dup_groups["count"]>1]

            inv_dup_groups = inv_df.groupby(["INV_InvoiceNumber","INV_GSTIN"]).size().reset_index(name="count")
            inv_dup_groups = inv_dup_groups[inv_dup_groups["count"]>1]

            # Prepare result containers
            matched_rows = []           # rows to go to Matched_Data (list of dict)
            invoices_only_rows = []     # Data_in_Invoice_Only
            books_only_rows = []        # Data_in_Books_Only
            exception_rows = []         # Exception_Report

            # Build maps for easy fetching by normalized invoice number -> list of row dicts
            led_map = {r["LED_rowid"]: r for _, r in led_df.iterrows()}
            inv_map = {r["INV_rowid"]: r for _, r in inv_df.iterrows()}

            inv_by_no_map = {}
            for _, r in inv_df.iterrows():
                inv_by_no_map.setdefault(r["INV_InvoiceNumber"], []).append(r)

            led_by_no_map = {}
            for _, r in led_df.iterrows():
                led_by_no_map.setdefault(r["LED_InvoiceNumber"], []).append(r)

            # Keep track of consumed ledger rows (so fallback matches don't appear as Books Only)
            led_consumed = set()
            inv_consumed = set()

            st.info("Performing deterministic matching per spec (Invoice# -> GSTIN -> tolerances).")
            progress_bar = st.progress(0)
            total = len(inv_df) if len(inv_df) > 0 else 1
            for idx, inv in enumerate(inv_df.itertuples(index=False)):
                progress_bar.progress(int((idx+1)/total*100))
                norm_no = inv.INV_InvoiceNumber
                # 1) if invoice number exists in ledger
                if norm_no in led_by_no_map and norm_no != "":
                    # evaluate each ledger row with that invoice number (there could be multiple)
                    candidates = led_by_no_map[norm_no]
                    # we will try to find a ledger with same GSTIN first
                    chosen = None
                    for led in candidates:
                        if led["LED_GSTIN"] == inv.INV_GSTIN:
                            chosen = led
                            break
                    # if none with same GSTIN, choose first candidate (but will be flagged GSTIN mismatch)
                    if chosen is None:
                        chosen = candidates[0]
                        # GSTIN mismatch exception later

                    # Now compare GSTIN exact
                    if inv.INV_GSTIN != chosen["LED_GSTIN"]:
                        # Exception E_GSTIN_MISMATCH
                        exception_rows.append({
                            "Exception Code": "E_GSTIN_MISMATCH",
                            "Exception Tag": "GSTIN mismatch between Invoice and Ledger",
                            "Invoice Number": inv.INV_InvoiceNumber_raw,
                            "GSTIN": inv.INV_GSTIN,
                            "Supplier Name": inv.INV_Name,
                            "Invoice Date (Invoice)": inv.INV_InvoiceDate,
                            "Invoice Date (Books)": chosen["LED_InvoiceDate"],
                            "Date Diff": "" if (inv.INV_InvoiceDate is None or chosen["LED_InvoiceDate"] is None) else abs((inv.INV_InvoiceDate - chosen["LED_InvoiceDate"]).days),
                            "Taxable (Invoice)": inv.INV_Taxable,
                            "Taxable (Books)": chosen["LED_Taxable"],
                            "Taxable Diff": "" if (pd.isna(inv.INV_Taxable) or pd.isna(chosen["LED_Taxable"])) else (chosen["LED_Taxable"] - inv.INV_Taxable),
                            "IGST (Invoice)": inv.INV_IGST,
                            "IGST (Books)": chosen["LED_IGST"],
                            "IGST Diff": "" if (pd.isna(inv.INV_IGST) or pd.isna(chosen["LED_IGST"])) else (chosen["LED_IGST"] - inv.INV_IGST),
                            "CGST (Invoice)": inv.INV_CGST,
                            "CGST (Books)": chosen["LED_CGST"],
                            "CGST Diff": "" if (pd.isna(inv.INV_CGST) or pd.isna(chosen["LED_CGST"])) else (chosen["LED_CGST"] - inv.INV_CGST),
                            "SGST (Invoice)": inv.INV_SGST,
                            "SGST (Books)": chosen["LED_SGST"],
                            "SGST Diff": "" if (pd.isna(inv.INV_SGST) or pd.isna(chosen["LED_SGST"])) else (chosen["LED_SGST"] - inv.INV_SGST),
                            "Invoice Value (Invoice)": inv.INV_Total,
                            "Invoice Value (Books)": chosen["LED_Total"],
                            "Invoice Value Diff": "" if (pd.isna(inv.INV_Total) or pd.isna(chosen["LED_Total"])) else (chosen["LED_Total"] - inv.INV_Total),
                            "GSTIN Status": inv.INV_GSTIN_Status if INV_COL_gstin_status else "",
                            "Remarks": "GSTIN differs between invoice and ledger."
                        })
                        # mark consumed so the ledger row won't appear in Books Only
                        led_consumed.add(chosen["LED_rowid"])
                        inv_consumed.add(inv.INV_rowid)
                        continue  # move to next invoice

                    # GSTIN matched; now check date and amounts within tolerances
                    # date
                    date_ok = True
                    date_diff_days = ""
                    if inv.INV_InvoiceDate is None or chosen["LED_InvoiceDate"] is None:
                        # if either missing, treat as mismatch (exception)
                        date_ok = False
                    else:
                        date_diff_days = abs((inv.INV_InvoiceDate - chosen["LED_InvoiceDate"]).days)
                        if date_diff_days > date_tolerance_days:
                            date_ok = False

                    # taxable
                    taxable_ok = True
                    taxable_diff = None
                    if pd.isna(inv.INV_Taxable) or pd.isna(chosen["LED_Taxable"]):
                        taxable_ok = False
                    else:
                        taxable_diff = abs(inv.INV_Taxable - chosen["LED_Taxable"])
                        if taxable_diff > tol_taxable:
                            taxable_ok = False

                    # IGST
                    igst_ok = True
                    if not (pd.isna(inv.INV_IGST) or pd.isna(chosen["LED_IGST"])):  # both present
                        if abs(inv.INV_IGST - chosen["LED_IGST"]) > tol_igst:
                            igst_ok = False
                    else:
                        # if both NaN treat as ok; if one missing -> not ok
                        if pd.isna(inv.INV_IGST) != pd.isna(chosen["LED_IGST"]):
                            igst_ok = False

                    # CGST
                    cgst_ok = True
                    if not (pd.isna(inv.INV_CGST) or pd.isna(chosen["LED_CGST"])):  # both present
                        if abs(inv.INV_CGST - chosen["LED_CGST"]) > tol_cgst:
                            cgst_ok = False
                    else:
                        if pd.isna(inv.INV_CGST) != pd.isna(chosen["LED_CGST"]):
                            cgst_ok = False

                    # SGST
                    sgst_ok = True
                    if not (pd.isna(inv.INV_SGST) or pd.isna(chosen["LED_SGST"])):  # both present
                        if abs(inv.INV_SGST - chosen["LED_SGST"]) > tol_sgst:
                            sgst_ok = False
                    else:
                        if pd.isna(inv.INV_SGST) != pd.isna(chosen["LED_SGST"]):
                            sgst_ok = False

                    # total
                    total_ok = True
                    if pd.isna(inv.INV_Total) or pd.isna(chosen["LED_Total"]):
                        total_ok = False
                    else:
                        if abs(inv.INV_Total - chosen["LED_Total"]) > tol_total:
                            total_ok = False

                    # GSTIN cancelled check (from invoice)
                    gstin_cancelled = False
                    gstin_status = inv.INV_GSTIN_Status if INV_COL_gstin_status else ""
                    if gstin_status and str(gstin_status).strip().lower() in ["cancelled","inactive","suspended"]:
                        gstin_cancelled = True
                    cancellation_date = inv.INV_Cancellation_Date if hasattr(inv, "INV_Cancellation_Date") else ""
                    if pd.notna(cancellation_date) and str(cancellation_date).strip() != "":
                        gstin_cancelled = True

                    # duplicates detection (invoice duplicates in invoices or ledger)
                    is_inv_dup = ((inv.INV_InvoiceNumber, inv.INV_GSTIN) in set(tuple(x) for x in inv_dup_groups[["INV_InvoiceNumber","INV_GSTIN"]].values)) if not inv_dup_groups.empty else False
                    is_led_dup = ((chosen["LED_InvoiceNumber"], chosen["LED_GSTIN"]) in set(tuple(x) for x in led_dup_groups[["LED_InvoiceNumber","LED_GSTIN"]].values)) if not led_dup_groups.empty else False

                    # If all OK -> Matched_Data row (remember we must use formulas for difference columns in Excel)
                    if date_ok and taxable_ok and igst_ok and cgst_ok and sgst_ok and total_ok and not gstin_cancelled:
                        matched_rows.append({
                            "Invoice Number": inv.INV_InvoiceNumber_raw,
                            "GSTIN": inv.INV_GSTIN,
                            "Supplier Name": inv.INV_Name,
                            "Invoice Date (Invoice)": inv.INV_InvoiceDate,
                            "Invoice Date (Books)": chosen["LED_InvoiceDate"],
                            "Date Diff Days": date_diff_days,
                            "Taxable (Invoice)": inv.INV_Taxable,
                            "Taxable (Books)": chosen["LED_Taxable"],
                            "IGST (Invoice)": inv.INV_IGST,
                            "IGST (Books)": chosen["LED_IGST"],
                            "CGST (Invoice)": inv.INV_CGST,
                            "CGST (Books)": chosen["LED_CGST"],
                            "SGST (Invoice)": inv.INV_SGST,
                            "SGST (Books)": chosen["LED_SGST"],
                            "Invoice Value (Invoice)": inv.INV_Total,
                            "Invoice Value (Books)": chosen["LED_Total"],
                            # we do not store difference numbers here; formulas will be added during Excel write
                            "LED_rowid": chosen["LED_rowid"],
                            "INV_rowid": inv.INV_rowid
                        })
                        # mark ledger and invoice as consumed (so they're not included in Books Only / Invoice Only)
                        led_consumed.add(chosen["LED_rowid"])
                        inv_consumed.add(inv.INV_rowid)
                    else:
                        # Build exception rows with specific codes according to failing checks
                        # priority: cancelled GSTIN, date, taxable, IGST, CGST, SGST, total
                        if gstin_cancelled:
                            code = "E_GSTIN_CANCELLED"
                            tag = "GSTIN of Supplier has been cancelled/inactive"
                        elif not date_ok:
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
                            "Invoice Number": inv.INV_InvoiceNumber_raw,
                            "GSTIN": inv.INV_GSTIN,
                            "Supplier Name": inv.INV_Name,
                            "Invoice Date (Invoice)": inv.INV_InvoiceDate,
                            "Invoice Date (Books)": chosen["LED_InvoiceDate"],
                            "Date Diff": date_diff_days,
                            "Taxable (Invoice)": inv.INV_Taxable,
                            "Taxable (Books)": chosen["LED_Taxable"],
                            "Taxable Diff": "" if (pd.isna(inv.INV_Taxable) or pd.isna(chosen["LED_Taxable"])) else (chosen["LED_Taxable"] - inv.INV_Taxable),
                            "IGST (Invoice)": inv.INV_IGST,
                            "IGST (Books)": chosen["LED_IGST"],
                            "IGST Diff": "" if (pd.isna(inv.INV_IGST) or pd.isna(chosen["LED_IGST"])) else (chosen["LED_IGST"] - inv.INV_IGST),
                            "CGST (Invoice)": inv.INV_CGST,
                            "CGST (Books)": chosen["LED_CGST"],
                            "CGST Diff": "" if (pd.isna(inv.INV_CGST) or pd.isna(chosen["LED_CGST"])) else (chosen["LED_CGST"] - inv.INV_CGST),
                            "SGST (Invoice)": inv.INV_SGST,
                            "SGST (Books)": chosen["LED_SGST"],
                            "SGST Diff": "" if (pd.isna(inv.INV_SGST) or pd.isna(chosen["LED_SGST"])) else (chosen["LED_SGST"] - inv.INV_SGST),
                            "Invoice Value (Invoice)": inv.INV_Total,
                            "Invoice Value (Books)": chosen["LED_Total"],
                            "Invoice Value Diff": "" if (pd.isna(inv.INV_Total) or pd.isna(chosen["LED_Total"])) else (chosen["LED_Total"] - inv.INV_Total),
                            "GSTIN Status": inv.INV_GSTIN_Status if INV_COL_gstin_status else "",
                            "Remarks": tag
                        })
                        # mark consumed for the ledger row used in exception
                        led_consumed.add(chosen["LED_rowid"])
                        inv_consumed.add(inv.INV_rowid)
                else:
                    # invoice number not present in ledger -> attempt fallback matching before declaring Invoice Only
                    # --- FALLBACK LOGIC STARTS HERE ---
                    fallback_found = False

                    # 1) Try match by same GSTIN first (if GSTIN available)
                    if inv.INV_GSTIN and inv.INV_GSTIN != "":
                        candidates_gstin = led_df[led_df["LED_GSTIN"] == inv.INV_GSTIN]
                        # exclude ledger rows already consumed
                        if not candidates_gstin.empty:
                            for _, led_row in candidates_gstin.iterrows():
                                if led_row["LED_rowid"] in led_consumed:
                                    continue
                                # check date within tolerance
                                date_ok = False
                                if inv.INV_InvoiceDate is not None and led_row["LED_InvoiceDate"] is not None:
                                    date_diff = abs((inv.INV_InvoiceDate - led_row["LED_InvoiceDate"]).days)
                                    if date_diff <= date_tolerance_days:
                                        date_ok = True
                                # amounts checks
                                taxable_ok = True
                                if pd.isna(inv.INV_Taxable) or pd.isna(led_row["LED_Taxable"]):
                                    taxable_ok = False
                                else:
                                    if abs(inv.INV_Taxable - led_row["LED_Taxable"]) > tol_taxable:
                                        taxable_ok = False

                                # IGST
                                igst_ok = True
                                if not (pd.isna(inv.INV_IGST) or pd.isna(led_row["LED_IGST"])):
                                    if abs(inv.INV_IGST - led_row["LED_IGST"]) > tol_igst:
                                        igst_ok = False
                                else:
                                    if pd.isna(inv.INV_IGST) != pd.isna(led_row["LED_IGST"]):
                                        igst_ok = False

                                # CGST
                                cgst_ok = True
                                if not (pd.isna(inv.INV_CGST) or pd.isna(led_row["LED_CGST"])):
                                    if abs(inv.INV_CGST - led_row["LED_CGST"]) > tol_cgst:
                                        cgst_ok = False
                                else:
                                    if pd.isna(inv.INV_CGST) != pd.isna(led_row["LED_CGST"]):
                                        cgst_ok = False

                                # SGST
                                sgst_ok = True
                                if not (pd.isna(inv.INV_SGST) or pd.isna(led_row["LED_SGST"])):
                                    if abs(inv.INV_SGST - led_row["LED_SGST"]) > tol_sgst:
                                        sgst_ok = False
                                else:
                                    if pd.isna(inv.INV_SGST) != pd.isna(led_row["LED_SGST"]):
                                        sgst_ok = False

                                # total
                                total_ok = True
                                if pd.isna(inv.INV_Total) or pd.isna(led_row["LED_Total"]):
                                    total_ok = False
                                else:
                                    if abs(inv.INV_Total - led_row["LED_Total"]) > tol_total:
                                        total_ok = False

                                # if everything else matches within tolerances -> create Invoice Number mismatch exception
                                if date_ok and taxable_ok and igst_ok and cgst_ok and sgst_ok and total_ok:
                                    exception_rows.append({
                                        "Exception Code": "E_INVOICE_NUMBER_MISMATCH",
                                        "Exception Tag": "Everything matches except Invoice Number",
                                        "Invoice Number (Invoice)": inv.INV_InvoiceNumber_raw,
                                        "Invoice Number (Books)": led_row["LED_InvoiceNumber_raw"],
                                        "GSTIN": inv.INV_GSTIN,
                                        "Supplier Name": inv.INV_Name,
                                        "Invoice Date (Invoice)": inv.INV_InvoiceDate,
                                        "Invoice Date (Books)": led_row["LED_InvoiceDate"],
                                        "Date Diff": abs((inv.INV_InvoiceDate - led_row["LED_InvoiceDate"]).days) if (inv.INV_InvoiceDate and led_row["LED_InvoiceDate"]) else "",
                                        "Taxable (Invoice)": inv.INV_Taxable,
                                        "Taxable (Books)": led_row["LED_Taxable"],
                                        "Taxable Diff": "" if (pd.isna(inv.INV_Taxable) or pd.isna(led_row["LED_Taxable"])) else (led_row["LED_Taxable"] - inv.INV_Taxable),
                                        "IGST (Invoice)": inv.INV_IGST,
                                        "IGST (Books)": led_row["LED_IGST"],
                                        "CGST (Invoice)": inv.INV_CGST,
                                        "CGST (Books)": led_row["LED_CGST"],
                                        "SGST (Invoice)": inv.INV_SGST,
                                        "SGST (Books)": led_row["LED_SGST"],
                                        "Invoice Value (Invoice)": inv.INV_Total,
                                        "Invoice Value (Books)": led_row["LED_Total"],
                                        "Invoice Value Diff": "" if (pd.isna(inv.INV_Total) or pd.isna(led_row["LED_Total"])) else (led_row["LED_Total"] - inv.INV_Total),
                                        "GSTIN Status": inv.INV_GSTIN_Status if INV_COL_gstin_status else "",
                                        "Remarks": "Invoice numbers differ but all other fields match within tolerance"
                                    })
                                    led_consumed.add(led_row["LED_rowid"])
                                    inv_consumed.add(inv.INV_rowid)
                                    fallback_found = True
                                    break

                    # 2) If not found by same GSTIN, try matching by Date & amounts (GSTIN different)
                    if (not fallback_found):
                        # look for ledger rows not consumed and where dates within tolerance
                        candidates_date = led_df[led_df["LED_rowid"].apply(lambda x: x not in led_consumed)]
                        # iterate
                        for _, led_row in candidates_date.iterrows():
                            # require both dates present
                            if inv.INV_InvoiceDate is None or led_row["LED_InvoiceDate"] is None:
                                continue
                            date_diff = abs((inv.INV_InvoiceDate - led_row["LED_InvoiceDate"]).days)
                            if date_diff > date_tolerance_days:
                                continue
                            # now compare amounts
                            taxable_ok = True
                            if pd.isna(inv.INV_Taxable) or pd.isna(led_row["LED_Taxable"]):
                                taxable_ok = False
                            else:
                                if abs(inv.INV_Taxable - led_row["LED_Taxable"]) > tol_taxable:
                                    taxable_ok = False

                            igst_ok = True
                            if not (pd.isna(inv.INV_IGST) or pd.isna(led_row["LED_IGST"])):
                                if abs(inv.INV_IGST - led_row["LED_IGST"]) > tol_igst:
                                    igst_ok = False
                            else:
                                if pd.isna(inv.INV_IGST) != pd.isna(led_row["LED_IGST"]):
                                    igst_ok = False

                            cgst_ok = True
                            if not (pd.isna(inv.INV_CGST) or pd.isna(led_row["LED_CGST"])):
                                if abs(inv.INV_CGST - led_row["LED_CGST"]) > tol_cgst:
                                    cgst_ok = False
                            else:
                                if pd.isna(inv.INV_CGST) != pd.isna(led_row["LED_CGST"]):
                                    cgst_ok = False

                            sgst_ok = True
                            if not (pd.isna(inv.INV_SGST) or pd.isna(led_row["LED_SGST"])):
                                if abs(inv.INV_SGST - led_row["LED_SGST"]) > tol_sgst:
                                    sgst_ok = False
                            else:
                                if pd.isna(inv.INV_SGST) != pd.isna(led_row["LED_SGST"]):
                                    sgst_ok = False

                            total_ok = True
                            if pd.isna(inv.INV_Total) or pd.isna(led_row["LED_Total"]):
                                total_ok = False
                            else:
                                if abs(inv.INV_Total - led_row["LED_Total"]) > tol_total:
                                    total_ok = False

                            if taxable_ok and igst_ok and cgst_ok and sgst_ok and total_ok:
                                # Everything matches except invoice number and GSTIN (because GSTIN didn't match earlier)
                                exception_rows.append({
                                    "Exception Code": "E_INVOICE_AND_GSTIN_MISMATCH",
                                    "Exception Tag": "Everything matches except Invoice Number and GSTIN",
                                    "Invoice Number (Invoice)": inv.INV_InvoiceNumber_raw,
                                    "Invoice Number (Books)": led_row["LED_InvoiceNumber_raw"],
                                    "GSTIN (Invoice)": inv.INV_GSTIN,
                                    "GSTIN (Books)": led_row["LED_GSTIN"],
                                    "Supplier Name": inv.INV_Name,
                                    "Invoice Date (Invoice)": inv.INV_InvoiceDate,
                                    "Invoice Date (Books)": led_row["LED_InvoiceDate"],
                                    "Date Diff": date_diff,
                                    "Taxable (Invoice)": inv.INV_Taxable,
                                    "Taxable (Books)": led_row["LED_Taxable"],
                                    "IGST (Invoice)": inv.INV_IGST,
                                    "IGST (Books)": led_row["LED_IGST"],
                                    "CGST (Invoice)": inv.INV_CGST,
                                    "CGST (Books)": led_row["LED_CGST"],
                                    "SGST (Invoice)": inv.INV_SGST,
                                    "SGST (Books)": led_row["LED_SGST"],
                                    "Invoice Value (Invoice)": inv.INV_Total,
                                    "Invoice Value (Books)": led_row["LED_Total"],
                                    "Invoice Value Diff": "" if (pd.isna(inv.INV_Total) or pd.isna(led_row["LED_Total"])) else (led_row["LED_Total"] - inv.INV_Total),
                                    "Remarks": "Invoice number and GSTIN differ but dates and amounts match within tolerance"
                                })
                                led_consumed.add(led_row["LED_rowid"])
                                inv_consumed.add(inv.INV_rowid)
                                fallback_found = True
                                break

                    # 3) if no fallback match -> truly Invoice Only
                    if (not fallback_found):
                        invoices_only_rows.append({
                            "Invoice Number": inv.INV_InvoiceNumber_raw,
                            "GSTIN": inv.INV_GSTIN,
                            "Supplier Name": inv.INV_Name,
                            "Invoice Date": inv.INV_InvoiceDate,
                            "Taxable": inv.INV_Taxable,
                            "IGST": inv.INV_IGST,
                            "CGST": inv.INV_CGST,
                            "SGST": inv.INV_SGST,
                            "Invoice Value": inv.INV_Total
                        })

            # After processing invoices, detect ledger-only rows
            for _, led in led_df.iterrows():
                # skip consumed ledger rows (matched or used in exceptions)
                if led["LED_rowid"] in led_consumed:
                    continue
                if led["LED_InvoiceNumber"] not in inv_number_set or led["LED_InvoiceNumber"] == "":
                    books_only_rows.append({
                        "Invoice Number": led["LED_InvoiceNumber_raw"],
                        "GSTIN": led["LED_GSTIN"],
                        "Supplier Name": led["LED_Name"],
                        "Invoice Date": led["LED_InvoiceDate"],
                        "Taxable": led["LED_Taxable"],
                        "IGST": led["LED_IGST"],
                        "CGST": led["LED_CGST"],
                        "SGST": led["LED_SGST"],
                        "Invoice Value": led["LED_Total"
                        ]
                    })
                else:
                    # If invoice numbers match but ledger row not consumed, still include as Books Only
                    if led["LED_rowid"] not in led_consumed:
                        # if invoice number exists in invoice set but ledger row wasn't matched earlier (maybe duplicates), include it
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
                    "Exception Tag": "Duplicate entry in Ledger — same Invoice & GSTIN recorded multiple times",
                    "Invoice Number": row["LED_InvoiceNumber"],
                    "GSTIN": row["LED_GSTIN"],
                    "Supplier Name": "",
                    "Invoice Date (Invoice)": "",
                    "Invoice Date (Books)": "",
                    "Date Diff": "",
                    "Taxable (Invoice)": "",
                    "Taxable (Books)": "",
                    "Taxable Diff": "",
                    "IGST (Invoice)": "",
                    "IGST (Books)": "",
                    "IGST Diff": "",
                    "CGST (Invoice)": "",
                    "CGST (Books)": "",
                    "CGST Diff": "",
                    "SGST (Invoice)": "",
                    "SGST (Books)": "",
                    "SGST Diff": "",
                    "Invoice Value (Invoice)": "",
                    "Invoice Value (Books)": "",
                    "Invoice Value Diff": "",
                    "GSTIN Status": "",
                    "Remarks": "Duplicate ledger entries"
                })
            for _, row in inv_dup_groups.iterrows():
                exception_rows.append({
                    "Exception Code": "E_DUPLICATE_INVOICE_ENTRY",
                    "Exception Tag": "Duplicate invoice document — same Invoice & GSTIN appears multiple times",
                    "Invoice Number": row["INV_InvoiceNumber"],
                    "GSTIN": row["INV_GSTIN"],
                    "Supplier Name": "",
                    "Invoice Date (Invoice)": "",
                    "Invoice Date (Books)": "",
                    "Date Diff": "",
                    "Taxable (Invoice)": "",
                    "Taxable (Books)": "",
                    "Taxable Diff": "",
                    "IGST (Invoice)": "",
                    "IGST (Books)": "",
                    "IGST Diff": "",
                    "CGST (Invoice)": "",
                    "CGST (Books)": "",
                    "CGST Diff": "",
                    "SGST (Invoice)": "",
                    "SGST (Books)": "",
                    "SGST Diff": "",
                    "Invoice Value (Invoice)": "",
                    "Invoice Value (Books)": "",
                    "Invoice Value Diff": "",
                    "GSTIN Status": "",
                    "Remarks": "Duplicate invoice documents"
                })

            # Build summary numbers
            matched_count = len(matched_rows)
            invoices_only_count = len(invoices_only_rows)
            books_only_count = len(books_only_rows)
            exceptions_count = len(exception_rows)
            total_invoices = len(inv_df)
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
                "Invoice Date (Invoice)","Invoice Date (Books)","Date Difference (Days)",
                "Taxable (Invoice)","Taxable (Books)","Taxable Diff",
                "IGST (Invoice)","IGST (Books)","IGST Diff",
                "CGST (Invoice)","CGST (Books)","CGST Diff",
                "SGST (Invoice)","SGST (Books)","SGST Diff",
                "Invoice Value (Invoice)","Invoice Value (Books)","Invoice Value Diff"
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
                d_inv = r["Invoice Date (Invoice)"]
                d_led = r["Invoice Date (Books)"]
                ws_matched.cell(row=row_idx, column=4, value=d_inv.strftime("%d-%m-%Y") if d_inv else "")
                ws_matched.cell(row=row_idx, column=5, value=d_led.strftime("%d-%m-%Y") if d_led else "")
                # Date diff formula: =ABS(E{row_idx}-D{row_idx})
                col_D = get_column_letter(4)
                col_E = get_column_letter(5)
                ws_matched.cell(row=row_idx, column=6, value=f"=ABS({col_E}{row_idx}-{col_D}{row_idx})")

                # Taxable invoice and ledger
                ws_matched.cell(row=row_idx, column=7, value=r["Taxable (Invoice)"])
                ws_matched.cell(row=row_idx, column=8, value=r["Taxable (Books)"])
                # Taxable diff formula = H - G
                col_G = get_column_letter(7)
                col_H = get_column_letter(8)
                ws_matched.cell(row=row_idx, column=9, value=f"={col_H}{row_idx}-{col_G}{row_idx}")

                # IGST
                ws_matched.cell(row=row_idx, column=10, value=r["IGST (Invoice)"])
                ws_matched.cell(row=row_idx, column=11, value=r["IGST (Books)"])
                col_J = get_column_letter(10)
                col_K = get_column_letter(11)
                ws_matched.cell(row=row_idx, column=12, value=f"={col_K}{row_idx}-{col_J}{row_idx}")

                # CGST
                ws_matched.cell(row=row_idx, column=13, value=r["CGST (Invoice)"])
                ws_matched.cell(row=row_idx, column=14, value=r["CGST (Books)"])
                col_M = get_column_letter(13)
                col_N = get_column_letter(14)
                ws_matched.cell(row=row_idx, column=15, value=f"={col_N}{row_idx}-{col_M}{row_idx}")

                # SGST
                ws_matched.cell(row=row_idx, column=16, value=r["SGST (Invoice)"])
                ws_matched.cell(row=row_idx, column=17, value=r["SGST (Books)"])
                col_P = get_column_letter(16)
                col_Q = get_column_letter(17)
                ws_matched.cell(row=row_idx, column=18, value=f"={col_Q}{row_idx}-{col_P}{row_idx}")

                # Invoice totals
                ws_matched.cell(row=row_idx, column=19, value=r["Invoice Value (Invoice)"])
                ws_matched.cell(row=row_idx, column=20, value=r["Invoice Value (Books)"])
                col_S = get_column_letter(19)
                col_T = get_column_letter(20)
                ws_matched.cell(row=row_idx, column=21, value=f"={col_T}{row_idx}-{col_S}{row_idx}")

                row_idx += 1

            # Format numeric columns for matched sheet
            try:
                from openpyxl.styles.numbers import FORMAT_CURRENCY_INR_SIMPLE
            except Exception:
                # fallback format string for Indian Rupee with 2 decimals and thousand separators
                FORMAT_CURRENCY_INR_SIMPLE = u'₹#,##0.00'
            usd_cols = [7,8,10,11,13,14,16,17,19,20]  # numeric value columns
            for r in range(first_data_row, row_idx):
                for c in usd_cols:
                    cell = ws_matched.cell(row=r, column=c)
                    if cell.value is not None:
                        try:
                            cell.number_format = FORMAT_CURRENCY_INR_SIMPLE
                        except:
                            pass
                # date columns (already as strings)

            # Data_in_Invoice_Only sheet
            inv_only_headers = ["Invoice Number","GSTIN of Supplier","Legal/Trade Name","Invoice Date","Taxable Value","IGST","CGST","SGST","Invoice Value"]
            ws_inv_only = wb.create_sheet("Data_in_Invoice_Only")
            first_data_row_inv = add_sheet_with_headers(ws_inv_only, inv_only_headers)
            r = first_data_row_inv
            for row in invoices_only_rows:
                ws_inv_only.cell(row=r, column=1, value=row["Invoice Number"])
                ws_inv_only.cell(row=r, column=2, value=row["GSTIN"])
                ws_inv_only.cell(row=r, column=3, value=row["Supplier Name"])
                d = row["Invoice Date"]
                ws_inv_only.cell(row=r, column=4, value=d.strftime("%d-%m-%Y") if d else "")
                ws_inv_only.cell(row=r, column=5, value=row["Taxable"])
                ws_inv_only.cell(row=r, column=6, value=row["IGST"])
                ws_inv_only.cell(row=r, column=7, value=row["CGST"])
                ws_inv_only.cell(row=r, column=8, value=row["SGST"])
                ws_inv_only.cell(row=r, column=9, value=row["Invoice Value"])
                r += 1

            # Data_in_Books_Only sheet
            books_only_headers = ["Invoice Number","GSTIN of Supplier","Legal/Trade Name","Invoice Date","Taxable Value","IGST","CGST","SGST","Invoice Value"]
            ws_books_only = wb.create_sheet("Data_in_Books_Only")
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
                "Invoice Date (Invoice)","Invoice Date (Books)","Date Difference (Days)",
                "Taxable Value (Invoice)","Taxable Value (Books)","Taxable Diff",
                "IGST (Invoice)","IGST (Books)","IGST Diff",
                "CGST (Invoice)","CGST (Books)","CGST Diff",
                "SGST (Invoice)","SGST (Books)","SGST Diff",
                "Invoice Value (Invoice)","Invoice Value (Books)","Invoice Value Diff",
                "GSTIN Status","Remarks"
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
                d_inv = er.get("Invoice Date (Invoice)")
                d_led = er.get("Invoice Date (Books)")
                ws_ex.cell(row=r, column=6, value=d_inv.strftime("%d-%m-%Y") if (d_inv and not pd.isna(d_inv)) else "")
                ws_ex.cell(row=r, column=7, value=d_led.strftime("%d-%m-%Y") if (d_led and not pd.isna(d_led)) else "")
                # date diff formula = ABS(G{r}-F{r})
                colF = get_column_letter(6)
                colG = get_column_letter(7)
                ws_ex.cell(row=r, column=8, value=f"=ABS({colG}{r}-{colF}{r})")

                # taxable invoice/book values
                ws_ex.cell(row=r, column=9, value=er.get("Taxable (Invoice)",""))
                ws_ex.cell(row=r, column=10, value=er.get("Taxable (Books)",""))
                colI = get_column_letter(9); colJ = get_column_letter(10)
                ws_ex.cell(row=r, column=11, value=f"={colJ}{r}-{colI}{r}")

                # IGST
                ws_ex.cell(row=r, column=12, value=er.get("IGST (Invoice)",""))
                ws_ex.cell(row=r, column=13, value=er.get("IGST (Books)",""))
                colL = get_column_letter(12); colM = get_column_letter(13)
                ws_ex.cell(row=r, column=14, value=f"={colM}{r}-{colL}{r}")

                # CGST
                ws_ex.cell(row=r, column=15, value=er.get("CGST (Invoice)",""))
                ws_ex.cell(row=r, column=16, value=er.get("CGST (Books)",""))
                colO = get_column_letter(15); colP = get_column_letter(16)
                ws_ex.cell(row=r, column=17, value=f"={colP}{r}-{colO}{r}")

                # SGST
                ws_ex.cell(row=r, column=18, value=er.get("SGST (Invoice)",""))
                ws_ex.cell(row=r, column=19, value=er.get("SGST (Books)",""))
                colQ = get_column_letter(18); colR = get_column_letter(19)
                ws_ex.cell(row=r, column=20, value=f"={colR}{r}-{colQ}{r}")

                # totals
                ws_ex.cell(row=r, column=21, value=er.get("Invoice Value (Invoice)",""))
                ws_ex.cell(row=r, column=22, value=er.get("Invoice Value (Books)",""))
                colU = get_column_letter(21); colV = get_column_letter(22)
                ws_ex.cell(row=r, column=23, value=f"={colV}{r}-{colU}{r}")

                ws_ex.cell(row=r, column=24, value=er.get("GSTIN Status",""))
                ws_ex.cell(row=r, column=25, value=er.get("Remarks",""))
                r += 1

            # Audit_Trial sheet (last)
            ws_audit = wb.create_sheet("Audit_Trial")
            headers = [
                "Run_ID","Start_IST","End_IST","Duration_Seconds","User_ID","Device_ID",
                "Invoices_File_Name","Invoices_File_SHA256","Ledger_File_Name","Ledger_File_SHA256",
                "Date_Tolerance_Days","Taxable_Tolerance_₹","IGST_Tolerance_₹","CGST_Tolerance_₹","SGST_Tolerance_₹","Invoice_Value_Tolerance_₹",
                "Total_Invoices_Processed","Total_Ledger_Rows","Matched_Count","Invoice_Only_Count","Books_Only_Count","Exception_Count",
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
            output_filename = f"Invoice_Ledger_Reconciliation_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
            values = [
                run_id, start_ist, end_ist, duration, user_id, dev_id,
                invoices_file.name, invoices_hash, ledger_file.name, ledger_hash,
                date_tolerance_days, tol_taxable, tol_igst, tol_cgst, tol_sgst, tol_total,
                total_invoices, total_ledger, matched_count, invoices_only_count, books_only_count, exceptions_count,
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
            st.write(f"Matched: {matched_count}, Invoice only: {invoices_only_count}, Books only: {books_only_count}, Exceptions: {exceptions_count}")
            st.download_button("Download Reconciliation Excel", data=in_memory, file_name=output_filename, mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


# allow module to be run standalone
if __name__ == "__main__":
    run_invoice_ledger_reco()
