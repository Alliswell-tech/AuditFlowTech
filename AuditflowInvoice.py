# app.py
import os
import io
import re
import time
import json
import fitz  # PyMuPDF
import requests
import pandas as pd
import streamlit as st
import google.generativeai as genai
from google.cloud import vision
from datetime import datetime
from dateutil import parser as dateparser

# ---------------- CONFIG ----------------
GSTIN_API_KEY = ""  # replace if needed
GSTIN_API_URL = "http://sheet.gstincheck.co.in/check"
GEMINI_MODEL = "gemini-1.5-flash"  # lower quota usage + faster
MAX_GEMINI_RETRIES = 5
GEMINI_RETRY_BACKOFF = 2  # exponential backoff multiplier (seconds)
# ----------------------------------------

# ---------- Helpers ----------
GSTIN_REGEX = re.compile(r'^[0-9]{2}[A-Z]{5}[0-9]{4}[A-Z][1-9A-Z]Z[0-9A-Z]$')

COMMON_OCR_MAP = {
    'O': '0', 'o': '0',
    'I': '1', 'i': '1',
    'L': '1', 'l': '1',
    'S': '5', 's': '5',
    'Z': '2', 'z': '2'
}

def normalize_date(date_str):
    """
    Normalize invoice dates to Indian format DD-MM-YYYY.
    Handles dots, slashes, and text month names.
    """
    if not date_str or str(date_str).strip() == "":
        return ""
    s = str(date_str).strip()

    # Force Indian interpretation: day first
    try:
        dt = dateparser.parse(s, dayfirst=True, fuzzy=True)
        return dt.strftime("%d-%m-%Y")
    except Exception:
        pass

    # Manual fallback for dotted or numeric formats (e.g., 07.06.2025 or 7/6/25)
    m = re.search(r'(\d{1,2})[./-](\d{1,2})[./-](\d{2,4})', s)
    if m:
        day, month, year = m.groups()
        # Expand 2-digit year to 4 digits
        if len(year) == 2:
            year = "20" + year
        try:
            dt = datetime(int(year), int(month), int(day))
            return dt.strftime("%d-%m-%Y")
        except:
            return f"{day.zfill(2)}-{month.zfill(2)}-{year}"
    return ""


def parse_amount(val):
    if val is None:
        return None
    s = str(val).strip()
    if s == "":
        return None
    # remove currency symbols and words, keep digits, dot and commas
    s = re.sub(r'[^\d\.,\-]', '', s)
    # If both comma and dot present, assume comma thousands, dot decimals or vice versa.
    # Replace commas in thousands (e.g., 1,04,918 -> 104918) by removing all commas then convert.
    s = s.replace(',', '')
    try:
        return float(s)
    except:
        # As fallback, try to extract first number
        m = re.search(r'[-]?\d+(\.\d+)?', s)
        if m:
            return float(m.group(0))
        return None

def clean_json_text(resp_text):
    """
    Clean model output - strip markdown fences and try to extract JSON object.
    """
    if not resp_text:
        return ""
    txt = resp_text.strip()
    # remove ```json and ``` fences
    txt = re.sub(r'```(?:json)?', '', txt)
    txt = txt.strip()
    # If it starts with something not {, try to find {...}
    if txt and txt[0] != '{':
        m = re.search(r'(\{[\s\S]*\})', txt)
        if m:
            txt = m.group(1)
    return txt

def attempt_json_load(txt):
    try:
        return json.loads(txt), None
    except Exception as e:
        return None, str(e)

def try_gemini_parse(api_key, invoice_text, buyer_gstin):
    """
    Call Gemini with retries and return dict or {'error': msg}
    """
    genai.configure(api_key=api_key)
    model = genai.GenerativeModel(model_name=GEMINI_MODEL)
    # Strict prompt to force JSON-only output
    prompt = f"""
You are a strict JSON extractor for Indian GST invoices.

Extract **only the SUPPLIER (SELLER)** details, not the buyer.
The BUYER (the company being audited) has GSTIN: {buyer_gstin}

Ignore any details related to this buyer GSTIN or its name.
Only extract the supplier's GSTIN and supplier name.

In invoices, the SUPPLIER is usually mentioned under headings like:
"Supplier", "Seller", "From", "Tax Invoice by", "Issued by", or "Registered Supplier".

Ignore details under headings like:
"Buyer", "Bill To", "Recipient", "Ship To", or "Customer".

Output a JSON object with exactly these keys:
{{
  "GSTIN": "",
  "Name": "",
  "InvoiceNumber": "",
  "InvoiceDate": "",
  "PlaceOfSupply": "",
  "InvoiceType": "",
  "TaxableValue": "",
  "IGST": "",
  "CGST": "",
  "SGST": "",
  "TotalInvoiceValue": "",
  "RoundOff": "",
  "HSN": ""
}}

Ensure the GSTIN and Name belong to the SUPPLIER, not the buyer.
If multiple GSTINs are found, exclude {buyer_gstin} and choose the one nearest the word "Supplier" or "From".
If buyer GSTIN appears in the invoice, ignore that completely.

--- INVOICE_TEXT_START ---
{invoice_text}
--- END ---
"""
   
    attempt = 0
    wait = 1
    last_text = ""
    while attempt < MAX_GEMINI_RETRIES:
        try:
            resp = model.generate_content(prompt)
            raw = resp.text or ""
            last_text = raw
            cleaned = clean_json_text(raw)
            parsed, err = attempt_json_load(cleaned)
            if parsed:
                return parsed
            else:
                # try fallback: extract JSON-like substring more loosely
                m = re.search(r'(\{[\s\S]{10,}\})', raw)
                if m:
                    cleaned2 = m.group(1)
                    parsed2, err2 = attempt_json_load(cleaned2)
                    if parsed2:
                        return parsed2
                # Not parseable; return an error with snippet
                return {{"error": f"Invalid JSON from model. Snippet: {cleaned[:300]}"}}
        except Exception as e:
            errtxt = str(e)
            # handle rate limit message heuristics
            if 'quota' in errtxt.lower() or '429' in errtxt:
                # backoff and retry
                backoff = wait * GEMINI_RETRY_BACKOFF
                time.sleep(backoff)
                wait *= GEMINI_RETRY_BACKOFF
                attempt += 1
                continue
            return {{"error": f"Gemini call failed: {errtxt}"}}
    # after retries
    return {{"error": f"Gemini retries exhausted. Last response: {last_text[:300]}"}}

def is_valid_gstin(gstin):
    if not gstin:
        return False
    gstin = re.sub(r'\s+', '', str(gstin)).upper()
    return True if GSTIN_REGEX.match(gstin) else False

def try_fix_gstin(gstin):
    """
    Try several common OCR fixes and validate.
    Returns best candidate or original upper-stripped.
    """
    if not gstin:
        return ""
    g = re.sub(r'\s+', '', str(gstin)).upper()
    if is_valid_gstin(g):
        return g
    # generate a few candidates by replacing common confusions
    candidates = set()
    candidates.add(g)
    # full-map replace
    trans = {{ord(k):v for k,v in COMMON_OCR_MAP.items()}}
    candidates.add(g.translate(trans))
    # replace only letters in digit positions heuristically:
    # try replace characters at positions where digits expected (0,1 and 10 etc)
    # we'll produce a few variants by toggling mappings
    def variants(s):
        res = set([s])
        for i,ch in enumerate(s):
            if ch in COMMON_OCR_MAP:
                mapped = s[:i] + COMMON_OCR_MAP[ch] + s[i+1:]
                res.add(mapped)
        return res

    for cand in list(candidates):
        variants_set = variants(cand)
        candidates.update(variants_set)

    # finally test all candidates
    for cand in candidates:
        if is_valid_gstin(cand):
            return cand
    # if none valid, return uppercase cleaned original
    return g

def validate_gstin_api(gstin):
    if not gstin:
        return {{"GSTIN_Status": "", "Legal_Name": "", "Trade_Name": "", "Cancellation_Date":"", "State_Jurisdiction":""}}
    url = f"{GSTIN_API_URL}/{GSTIN_API_KEY}/{gstin}"
    try:
        r = requests.get(url, timeout=15)
        if r.status_code == 200:
            resp = r.json()
            if resp.get("flag"):
                data = resp.get("data", {{}})
                return {{
                    "GSTIN_Status": data.get("sts", ""),
                    "Legal_Name": data.get("lgnm", ""),
                    "Trade_Name": data.get("tradeNam", ""),
                    "Cancellation_Date": data.get("cxdt", ""),
                    "State_Jurisdiction": data.get("stj", "")
                }}
            else:
                return {{"GSTIN_Status":"Invalid","Legal_Name":"","Trade_Name":"","Cancellation_Date":"","State_Jurisdiction":""}}
        else:
            return {{"GSTIN_Status": f"APIErr:{r.status_code}", "Legal_Name":"","Trade_Name":"","Cancellation_Date":"","State_Jurisdiction":""}}
    except Exception as e:
        return {{"GSTIN_Status": f"Err:{e}", "Legal_Name":"","Trade_Name":"","Cancellation_Date":"","State_Jurisdiction":""}}

# ---------- OCR using Google Vision ----------
def vision_ocr_from_image(credentials_path, image_bytes):
    os.environ['GOOGLE_APPLICATION_CREDENTIALS'] = credentials_path
    client = vision.ImageAnnotatorClient()
    image = vision.Image(content=image_bytes)
    response = client.document_text_detection(image=image)
    return response.full_text_annotation.text or ""

def extract_text_from_pdf(file_path, credentials_path):
    # Try quick text extraction from PDF pages
    text = ""
    try:
        doc = fitz.open(file_path)
        for p in doc:
            page_text = p.get_text("text")
            text += page_text + "\n"
        # If text found, return it
        if text.strip():
            return text
        # else render pages to images and use OCR
        all_text = ""
        for page_index in range(len(doc)):
            pix = doc.load_page(page_index).get_pixmap(matrix=fitz.Matrix(2,2))
            img_bytes = pix.tobytes(output="png")
            page_text = vision_ocr_from_image(credentials_path, img_bytes)
            all_text += page_text + "\n"
        return all_text
    except Exception as e:
        return ""

def extract_text_any(file_path, credentials_path):
    ext = file_path.lower()
    if ext.endswith(".pdf"):
        return extract_text_from_pdf(file_path, credentials_path)
    elif ext.endswith((".jpg", ".jpeg", ".png", ".tiff")):
        try:
            with open(file_path, "rb") as f:
                b = f.read()
            return vision_ocr_from_image(credentials_path, b)
        except Exception:
            return ""
    else:
        return ""

def run_invoice_extraction():
    # Main title of the app
    st.title("🤖 CogniVoice - Invoice Data Extraction")

    # Sidebar for creator information
    with st.sidebar:
        st.header("Created by")
        st.write("**Nandeesh Balekoppadaramane**")
        st.write("**Akanksha Gupta**")

    st.markdown(f"""
    **Provide:**  
    1️⃣ Gemini API Key  
    2️⃣ Google Vision JSON credentials  
    3️⃣ Invoice files to process (.pdf/.jpg/.png)  
    4️⃣ GSTIN of the Buyer / Company being audited
    """
    )

    # Create two columns for inputs and outputs
    col1, col2 = st.columns(2)

    with col1:
        st.subheader("Inputs")
        gemini_key = st.text_input("Gemini API Key", type="password")
        gcp_key_file = st.file_uploader("Upload Google Vision JSON key file", type=["json"])
        uploaded_files = st.file_uploader("Upload invoice files", type=["pdf", "jpg", "jpeg", "png", "tiff"], accept_multiple_files=True)
        buyer_gstin = st.text_input("Enter Buyer GSTIN (the company's GSTIN being audited)").strip().upper()
        start_btn = st.button("Start Processing")

    # ---------- Streamlit main ----------
    with col2:
        st.subheader("Results")
        if start_btn:
            if not gemini_key:
                st.error("Provide Gemini API key.")
                st.stop()
            if not gcp_key_file:
                st.error("Upload Google Vision JSON credentials file.")
                st.stop()
            if not uploaded_files:
                st.error("Please upload at least one invoice file.")
                st.stop()
            if not buyer_gstin:
                st.error("Enter the Buyer GSTIN (your company's GSTIN).")
                st.stop()

            # save credentials temporarily
            creds_path = os.path.join(os.getcwd(), f"vision_key_{{int(time.time())}}.json")
            with open(creds_path, "wb") as f:
                f.write(gcp_key_file.read())

            st.info(f"Found {{len(uploaded_files)}} invoice files.")
            progress = st.progress(0)
            status_text = st.empty()

            results = []
            gstin_cache = {{}}  # cache for GSTIN API results
            extracted_gstins = set()
            
            temp_dir = os.path.join(os.getcwd(), "temp_invoices")
            os.makedirs(temp_dir, exist_ok=True)

            for idx, uploaded_file in enumerate(uploaded_files, start=1):
                fname = uploaded_file.name
                status_text.info(f"Processing {{fname}} ({{idx}}/{{len(uploaded_files)}})")
                
                file_path_full = os.path.join(temp_dir, fname)
                with open(file_path_full, "wb") as f:
                    f.write(uploaded_file.getbuffer())

                # 1) extract text (pdf direct or OCR)
                raw_text = extract_text_any(file_path_full, creds_path)
                if not raw_text or raw_text.strip()=="":
                    # fallback: try simple pdf text with fitz if not already done
                    try:
                        doc = fitz.open(file_path_full)
                        rt = ""
                        for p in doc:
                            rt += p.get_text("text") + "\n"
                        raw_text = rt
                    except:
                        raw_text = ""

                # 2) send to Gemini to extract structured fields
                parsed = try_gemini_parse(gemini_key, raw_text, buyer_gstin)
                if "error" in parsed:
                    # If AI parsing fails, create partial row with raw text preserved
                    st.warning(f"AI parse problem for {{fname}}: {{parsed.get('error')[:200]}}")
                    parsed = {{
                        "GSTIN": "",
                        "Name": "",
                        "InvoiceNumber": "",
                        "InvoiceDate": "",
                        "PlaceOfSupply": "",
                        "InvoiceType": "",
                        "TaxableValue": "",
                        "IGST": "",
                        "CGST": "",
                        "SGST": "",
                        "TotalInvoiceValue": "",
                        "RoundOff": "",
                        "HSN": ""
                    }}

                # 3) Clean & normalize fields
                gstin_raw = parsed.get("GSTIN", "") or ""
                gstin_clean = try_fix_gstin(gstin_raw)
                extracted_gstins.add(gstin_clean) if gstin_clean else None

                inv_date_raw = parsed.get("InvoiceDate", "") or parsed.get("InvoiceDateText","")
                inv_date_norm = normalize_date(inv_date_raw)

                taxable = parse_amount(parsed.get("TaxableValue", "")) or parse_amount(parsed.get("Taxable_Value", "")) 
                igst = parse_amount(parsed.get("IGST", "")) or parse_amount(parsed.get("IGST_Value", ""))
                cgst = parse_amount(parsed.get("CGST", "")) or parse_amount(parsed.get("CGST_Value", ""))
                sgst = parse_amount(parsed.get("SGST", "")) or parse_amount(parsed.get("SGST_Value", ""))
                total = parse_amount(parsed.get("TotalInvoiceValue", "")) or parse_amount(parsed.get("Total", ""))
                roundoff = parse_amount(parsed.get("RoundOff", "")) or 0.0

                row = {{
                    "GSTIN": gstin_clean,
                    "Name": parsed.get("Name", ""),
                    "InvoiceNumber": parsed.get("InvoiceNumber", ""),
                    "InvoiceDate": inv_date_norm,
                    "PlaceOfSupply": parsed.get("PlaceOfSupply", ""),
                    "InvoiceType": parsed.get("InvoiceType", ""),
                    "TaxableValue": taxable,
                    "IGST": igst,
                    "CGST": cgst,
                    "SGST": sgst,
                    "TotalInvoiceValue": total,
                    "RoundOff": roundoff,
                    "HSN": parsed.get("HSN", ""),
                    "FileName": fname
                }}
                results.append(row)

                progress.progress(int(idx/len(uploaded_files)*100))

            status_text.success("Extraction & AI parsing done. Now validating GSTINs (unique only).")

            # Validate unique GSTINs
            unique_gstins = [g for g in sorted(extracted_gstins) if g]
            st.write(f"Unique GSTINs detected: {{len(unique_gstins)}}")
            for g in unique_gstins:
                if g in gstin_cache:
                    continue
                res = validate_gstin_api(g)
                gstin_cache[g] = res
                time.sleep(0.5)  # gentle pacing for API

            # Map GSTIN data back to rows
            for r in results:
                g = r.get("GSTIN", "")
                gst_info = gstin_cache.get(g, {{"GSTIN_Status":"","Legal_Name":"","Trade_Name":"","Cancellation_Date":"","State_Jurisdiction":""}})
                r["GSTIN_Status"] = gst_info.get("GSTIN_Status", "")
                r["Legal_Name"] = gst_info.get("Legal_Name", "")
                r["Trade_Name"] = gst_info.get("Trade_Name", "")
                r["Cancellation_Date"] = gst_info.get("Cancellation_Date", "")
                r["State_Jurisdiction"] = gst_info.get("State_Jurisdiction", "")

            # Build dataframe and ensure numeric columns are numeric
            df = pd.DataFrame(results, columns=[
                "GSTIN","Name","InvoiceNumber","InvoiceDate","PlaceOfSupply","InvoiceType",
                "TaxableValue","IGST","CGST","SGST","TotalInvoiceValue","RoundOff","HSN","FileName",
                "GSTIN_Status","Legal_Name","Trade_Name","Cancellation_Date","State_Jurisdiction"
            ])

            # Coerce numeric columns
            for col in ["TaxableValue","IGST","CGST","SGST","TotalInvoiceValue","RoundOff"]:
                df[col] = pd.to_numeric(df[col], errors='coerce')

            # Replace NaN dates with empty string (we already normalized to DD-MM-YYYY)
            df["InvoiceDate"] = df["InvoiceDate"].fillna("")

            # Save Excel to in-memory buffer
            output = io.BytesIO()
            with pd.ExcelWriter(output, engine='openpyxl') as writer:
                df.to_excel(writer, index=False, sheet_name='Purchase Invoices')
            
            st.success("Processing complete. You can now download the Excel file.")
            st.download_button(
                label="Download Purchase Invoices.xlsx",
                data=output.getvalue(),
                file_name="Purchase Invoices.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

            st.dataframe(df)
            # cleanup
            try:
                os.remove(creds_path)
                for f in os.listdir(temp_dir):
                    os.remove(os.path.join(temp_dir, f))
                os.rmdir(temp_dir)
            except Exception as e:
                st.warning(f"Could not clean up temporary files: {{e}}")

            st.info("Done.")

if __name__ == "__main__":
    run_invoice_extraction()
