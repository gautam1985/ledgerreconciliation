import streamlit as st
import pandas as pd
import pdfplumber
from fuzzywuzzy import fuzz
from fuzzywuzzy import process
import io
import re

# -------------------------------------------------------------------------
# PAGE CONFIGURATION
# -------------------------------------------------------------------------
st.set_page_config(page_title="AccuRec - Automated Accounts Reconciler", layout="wide")

st.title("💼 AccuRec: Professional Accounts Reconciler")
st.markdown("""
    Minimize manual effort and eliminate human errors. Upload your Excel or PDF reports 
    to automatically reconcile GST 2B, Bank Statements, and Party Ledgers.
""")
st.write("---")

# -------------------------------------------------------------------------
# CORE UTILITY & EXTRACTION FUNCTIONS
# -------------------------------------------------------------------------
def extract_pdf_to_df(pdf_file):
    """Safely extracts tables from structured PDFs like Bank Statements."""
    all_rows = []
    try:
        with pdfplumber.open(pdf_file) as pdf:
            for page in pdf.pages:
                table = page.extract_table()
                if table:
                    # Clean empty rows/columns often extracted from PDFs
                    filtered_table = [[cell if cell is not None else "" for cell in row] for row in table]
                    all_rows.extend(filtered_table)
        
        if all_rows:
            # Assume first row contains headers
            headers = [str(h).strip() for h in all_rows[0] if h is not None]
            # Ensure headers are unique
            unique_headers = []
            for i, h in enumerate(headers):
                if h == "" or h in unique_headers:
                    unique_headers.append(f"Column_{i}")
                else:
                    unique_headers.append(h)
                    
            data_rows = all_rows[1:]
            # Pad or truncate rows to match header length safely
            final_rows = []
            for row in data_rows:
                if len(row) < len(unique_headers):
                    row.extend([""] * (len(unique_headers) - len(row)))
                elif len(row) > len(unique_headers):
                    row = row[:len(unique_headers)]
                final_rows.append(row)
                
            return pd.DataFrame(final_rows, columns=unique_headers)
    except Exception as e:
        st.error(f"Error parsing PDF file: {e}")
    return pd.DataFrame()

def load_file(uploaded_file):
    """Loads either Excel or PDF files seamlessly into a DataFrame."""
    if uploaded_file is None:
        return None
    try:
        if uploaded_file.name.endswith(('.xlsx', '.xls')):
            return pd.read_excel(uploaded_file)
        elif uploaded_file.name.endswith('.pdf'):
            return extract_pdf_to_df(uploaded_file)
    except Exception as e:
        st.error(f"Error loading file {uploaded_file.name}: {e}")
    return None

def clean_invoice_num(inv_series):
    """Standardizes invoice numbers by removing special characters, leading zeros, and spaces."""
    return inv_series.astype(str).str.replace(r'[^a-zA-Z0-9]', '', regex=True).str.upper().str.lstrip('0')

def clean_amount(amt_series):
    """Converts dirty currency strings/numbers into clean floating-point values."""
    if amt_series.dtype == object:
        # Remove currency symbols, commas, and trailing whitespace
        cleaned = amt_series.astype(str).str.replace(r'[^\d\.\-]', '', regex=True)
        return pd.to_numeric(cleaned, errors='coerce').fillna(0.0)
    return pd.to_numeric(amt_series, errors='coerce').fillna(0.0)

# -------------------------------------------------------------------------
# INTERACTIVE INTERFACE TABS
# -------------------------------------------------------------------------
tabs = st.tabs([
    "📊 GST 2B vs Tally Match", 
    "🏦 Bank Statement Match", 
    "🤝 Party Ledger Matching"
])

# ==========================================
# MODULE 1: GST 2B VS TALLY MATCHING
# ==========================================
with tabs[0]:
    st.header("GST 2B Portal vs Tally Purchase Register")
    st.info("💡 Tip: Clean formatting happens automatically. Just match your columns below.")
    
    col1, col2 = st.columns(2)
    with col1:
        gst_file = st.file_uploader("Upload GST 2B (Excel)", type=["xlsx", "xls"], key="gst_main")
    with col2:
        tally_p_file = st.file_uploader("Upload Tally Purchase Register (Excel)", type=["xlsx", "xls"], key="tally_p_main")
        
    if gst_file and tally_p_file:
        df_gst = load_file(gst_file)
        df_tally = load_file(tally_p_file)
        
        st.success("Both files uploaded successfully!")
        
        st.subheader("🔧 Column Mapping Configuration")
        c1, c2, c3 = st.columns(3)
        with c1:
            gst_inv = st.selectbox("GST 2B Invoice No. Column", df_gst.columns, index=0)
            tally_inv = st.selectbox("Tally Invoice No. Column", df_tally.columns, index=0)
        with c2:
            gst_tax = st.selectbox("GST 2B Taxable Value Column", df_gst.columns, index=1 if len(df_gst.columns) > 1 else 0)
            tally_tax = st.selectbox("Tally Taxable Value Column", df_tally.columns, index=1 if len(df_tally.columns) > 1 else 0)
        with c3:
            gst_sup = st.selectbox("GST 2B Supplier Name Column", df_gst.columns, index=2 if len(df_gst.columns) > 2 else 0)
            tally_sup = st.selectbox("Tally Supplier Name Column", df_tally.columns, index=2 if len(df_tally.columns) > 2 else 0)
            
        allowed_diff = st.number_input("Allowed Roundoff Difference (₹)", value=1.00, step=0.50)

        if st.button("Run GST Reconciliation Engine"):
            with st.spinner("Processing matching matrices..."):
                # Data Normalization
                df_gst['match_inv'] = clean_invoice_num(df_gst[gst_inv])
                df_tally['match_inv'] = clean_invoice_num(df_tally[tally_inv])
                
                df_gst['match_tax'] = clean_amount(df_gst[gst_tax])
                df_tally['match_tax'] = clean_amount(df_tally[tally_tax])
                
                # Execute Full Outer Join to find matches, missing elements, and mismatches
                recon_df = pd.merge(
                    df_gst, df_tally, 
                    on='match_inv', 
                    how='outer', 
                    suffixes=('_Portal', '_Tally')
                )
                
                # Compute Status Flags
                recon_df['Tax_Difference'] = (recon_df['match_tax_Portal'] - recon_df['match_tax_Tally']).abs()
                
                conditions = [
                    (recon_df[gst_inv].isna()),
                    (recon_df[tally_inv].isna()),
                    (recon_df['Tax_Difference'] <= allowed_diff)
                ]
                choices = [
                    'Missing in GST 2B Portal (ITC Hold)',
                    'Missing in Tally Books (Not Recorded)',
                    'Matched Perfectly'
                ]
                recon_df['Reconciliation_Status'] = pd.DataFrame(conditions).idxmax() # Default fallback handler
                
                # Assign status dynamically based on rules
                recon_df['Reconciliation_Status'] = 'Tax Amount Mismatch'
                recon_df.loc[recon_df['Tax_Difference'] <= allowed_diff, 'Reconciliation_Status'] = 'Matched'
                recon_df.loc[recon_df[gst_inv].isna(), 'Reconciliation_Status'] = 'Missing in GST 2B (ITC At Risk)'
                recon_df.loc[recon_df[tally_inv].isna(), 'Reconciliation_Status'] = 'Missing in Tally'

                # Visualizing metrics
                st.subheader("📊 Reconciliation Summary")
                m1, m2, m3 = st.columns(3)
                m1.metric("Fully Matched Invoices", len(recon_df[recon_df['Reconciliation_Status'] == 'Matched']))
                m2.metric("Mismatched Tax Values", len(recon_df[recon_df['Reconciliation_Status'] == 'Tax Amount Mismatch']))
                m3.metric("Missing Vouchers", len(recon_df) - len(recon_df[recon_df['Reconciliation_Status'] == 'Matched']))
                
                # Display results
                st.dataframe(recon_df.drop(columns=['match_inv', 'match_tax_Portal', 'match_tax_Tally']), use_container_width=True)
                
                # Setup Download Stream
                output = io.BytesIO()
                with pd.ExcelWriter(output, engine='openpyxl') as writer:
                    recon_df.to_excel(writer, index=False, sheet_name='GST Recon Summary')
                
                st.download_button(
                    label="📥 Download GST Reconciliation Report",
                    data=output.getvalue(),
                    file_name="GST_2B_vs_Tally_Report.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )

# ==========================================
# MODULE 2: BANK STATEMENT RECONCILIATION
# ==========================================
with tabs[1]:
    st.header("Bank Statement vs Tally Bank Ledger Book")
    st.write("Cross-reference Bank PDF/Excel statements directly with your domestic Tally entries.")
    
    col1, col2 = st.columns(2)
    with col1:
        bank_file = st.file_uploader("Upload Bank Statement (Excel/PDF)", type=["xlsx", "xls", "pdf"], key="bank_main")
    with col2:
        tally_bank_file = st.file_uploader("Upload Tally Bank Book (Excel)", type=["xlsx", "xls"], key="tally_bank")
        
    if bank_file and tally_bank_file:
        df_bank = load_file(bank_file)
        df_tally_bank = load_file(tally_bank_file)
        
        st.success("Bank Data Loaded.")
        st.subheader("🔧 Select Amount and Reference Columns")
        
        bc1, bc2 = st.columns(2)
        with bc1:
            bank_amt = st.selectbox("Bank Statement Amount Column", df_bank.columns, key="b_amt")
        with bc2:
            tally_bank_amt = st.selectbox("Tally Bank Ledger Amount Column", df_tally_bank.columns, key="t_amt")
            
        if st.button("Run Bank Reconciliation"):
            with st.spinner("Processing financial transaction pairs..."):
                df_bank['clean_amt'] = clean_amount(df_bank[bank_amt]).abs()
                df_tally_bank['clean_amt'] = clean_amount(df_tally_bank[tally_bank_amt]).abs()
                
                # Match transactions strictly on absolute amount figures
                bank_recon = pd.merge(df_bank, df_tally_bank, on='clean_amt', how='outer', suffixes=('_Bank', '_Tally'))
                bank_recon['Status'] = 'Matched'
                bank_recon.loc[bank_recon[bank_amt].isna(), 'Status'] = 'Entry Only in Tally'
                bank_recon.loc[bank_recon[tally_bank_amt].isna(), 'Status'] = 'Unrecorded Clearing/Charge in Bank'
                
                st.dataframe(bank_recon, use_container_width=True)
                
                output = io.BytesIO()
                with pd.ExcelWriter(output, engine='openpyxl') as writer:
                    bank_recon.to_excel(writer, index=False, sheet_name='Bank Reconciliation')
                st.download_button("📥 Download Bank Recon Report", data=output.getvalue(), file_name="Bank_Reconciliation.xlsx")

# ==========================================
# MODULE 3: PARTY LEDGER MATCHING (FUZZY MATCH)
# ==========================================
with tabs[2]:
    st.header("Party Ledger Matching (Fuzzy Name Strings Allowed)")
    st.write("Match internal Buyer/Seller ledger accounts with outside balances even if names or spelling variants differ slightly.")
    
    col1, col2 = st.columns(2)
    with col1:
        my_ledger = st.file_uploader("Upload Your Ledger (Excel)", type=["xlsx", "xls"], key="my_led")
    with col2:
        party_ledger = st.file_uploader("Upload Client/Vendor Ledger (Excel)", type=["xlsx", "xls"], key="party_led")
        
    if my_ledger and party_ledger:
        df_my = load_file(my_ledger)
        df_party = load_file(party_ledger)
        
        lc1, lc2 = st.columns(2)
        with lc1:
            my_party_col = st.selectbox("Your Account Name Column", df_my.columns, key="m_p_col")
        with lc2:
            party_name_col = st.selectbox("External Vendor/Client Name Column", df_party.columns, key="p_n_col")
            
        fuzzy_threshold = st.slider("Name Similarity Match Sensitivity (Fuzzy Score)", 50, 100, 85)
        
        if st.button("Execute Cross-Ledger Match"):
            with st.spinner("Calculating string distances..."):
                matches = []
                
                # Iterate and find text similarities using FuzzyWuzzy ratio algorithms
                for name in df_my[my_party_col].dropna().unique():
                    party_names = df_party[party_name_col].dropna().unique()
                    best_match, score = process.extractOne(str(name), [str(p) for p in party_names], scorer=fuzz.token_sort_ratio)
                    
                    if score >= fuzzy_threshold:
                        matches.append({"Your Ledger Name": name, "Matched Party Name": best_match, "Confidence Score": f"{score}%"})
                
                match_summary_df = pd.DataFrame(matches)
                st.subheader("🤝 Found Accounts Relationship Links")
                st.dataframe(match_summary_df, use_container_width=True)