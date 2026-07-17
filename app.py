"""
AI-Powered Bank Statement Processing, Reconciliation & Tally XML Generator
File: app.py
Run: streamlit run app.py
"""

import streamlit as st
import pandas as pd
import numpy as np
import io
import zipfile
import re
from datetime import datetime
from rapidfuzz import process, fuzz
import xml.etree.ElementTree as ET
from typing import Tuple, List, Optional, Any, Dict

# ==========================================
# CONSTANTS & CONFIGURATION
# ==========================================
HEADER_SCAN_DEPTH = 40
FUZZY_MATCH_THRESHOLD = 80
FUZZY_LEDGER_THRESHOLD = 90
FUZZY_DEDUP_THRESHOLD = 92
MAX_ADJUSTMENT_ITERATIONS = 50
FLOAT_TOLERANCE = 0.01

EXPECTED_COLUMNS = {
    'Date': ['date', 'txn date', 'value date', 'transaction date'],
    'Narration': ['narration', 'description', 'particulars', 'remarks', 'details'],
    'Withdrawal': ['withdrawal', 'debit', 'dr', 'dr amount'],
    'Deposit': ['deposit', 'credit', 'cr', 'cr amount'],
    'Amount': ['amount', 'txn amount'],
    'CR_DR': ['cr/dr', 'dr/cr', 'type', 'txn type'],
    'Balance': ['balance', 'closing balance'],
    'RefNo': ['cheque no', 'ref no', 'reference', 'utr', 'transaction id']
}

BANK_PROFILES = {
    "Auto-Detect": EXPECTED_COLUMNS,
    "HDFC": {
        'Date': ['date', 'value dt'],
        'Narration': ['narration', 'description'],
        'Withdrawal': ['withdrawal amt.'],
        'Deposit': ['deposit amt.'],
        'Balance': ['closing balance'],
        'RefNo': ['chq./ref.no.']
    },
    "SBI": {
        'Date': ['txn date', 'value date'],
        'Narration': ['description'],
        'Withdrawal': ['debit'],
        'Deposit': ['credit'],
        'Balance': ['balance'],
        'RefNo': ['ref no./cheque no.']
    },
    "ICICI": {
        'Date': ['value date', 'transaction date'],
        'Narration': ['transaction remarks'],
        'Withdrawal': ['withdrawal amount (inr )', 'withdrawal'],
        'Deposit': ['deposit amount (inr )', 'deposit'],
        'Balance': ['balance (inr )', 'balance'],
        'RefNo': ['cheque number']
    },
    "Axis": {
        'Date': ['tran date', 'value date'],
        'Narration': ['particulars', 'transaction details'],
        'Withdrawal': ['debit'],
        'Deposit': ['credit'],
        'Balance': ['balance'],
        'RefNo': ['chq no']
    }
}

# ==========================================
# PAGE CONFIGURATION & CSS
# ==========================================
st.set_page_config(
    page_title="AI Bank & Tally Processor",
    page_icon="🏦",
    layout="wide",
    initial_sidebar_state="expanded"
)

st.markdown("""
    <style>
    .main-header { font-size: 2.2rem; font-weight: 700; color: #1E3A8A; margin-bottom: 0px; }
    .sub-header { font-size: 1.1rem; color: #6B7280; margin-bottom: 20px; }
    .step-title { font-size: 1.4rem; font-weight: 600; color: #047857; border-bottom: 2px solid #34D399; padding-bottom: 5px; margin-top: 10px; margin-bottom: 15px; }
    .warning-panel { background-color: #FEF2F2; border-left: 4px solid #EF4444; padding: 10px; margin-bottom: 15px; }
    </style>
""", unsafe_allow_html=True)

# ==========================================
# STATE MANAGEMENT
# ==========================================
def init_session():
    """Initialize all required session state variables."""
    if 'step_status' not in st.session_state:
        st.session_state.step_status = {i: (i == 1) for i in range(1, 12)}
    if 'current_step' not in st.session_state:
        st.session_state.current_step = 1
    if 'known_ledgers' not in st.session_state:
        st.session_state.known_ledgers = ['Suspense Account']
    if 'audit_log' not in st.session_state:
        st.session_state.audit_log = []
    if 'company_name' not in st.session_state:
        st.session_state.company_name = "My Company"
    if 'bank_profile' not in st.session_state:
        st.session_state.bank_profile = "Auto-Detect"

    keys = [
        'raw_bank', 'cleaned_bank', 'ledger_map', 'base_ledger_map', 'raw_sales', 
        'cleaned_sales', 'recon', 'adj_sales', 'adj_log', 'adj_unres', 'sv', 'rv', 'bv',
        'xml_sv', 'xml_rv', 'xml_bv', 'dashboard_metrics'
    ]
    for k in keys:
        if k not in st.session_state:
            st.session_state[k] = None

def log_audit(action: str):
    """Adds an entry to the audit log with a timestamp."""
    timestamp = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    st.session_state.audit_log.append(f"[{timestamp}] {action}")

def reset_state_from(step: int):
    """Clear downstream state when an upstream input changes."""
    for i in range(step + 1, 12):
        st.session_state.step_status[i] = False

    if step <= 1:
        st.session_state.cleaned_bank = None
    if step <= 3:
        st.session_state.ledger_map = None
        st.session_state.base_ledger_map = None
    if step <= 4:
        st.session_state.cleaned_sales = None
        st.session_state.recon = None
    if step <= 5:
        st.session_state.adj_sales = None
        st.session_state.adj_log = None
        st.session_state.adj_unres = None
    if step <= 6:
        st.session_state.sv = None
        st.session_state.rv = None
        st.session_state.bv = None
    if step <= 9:
        st.session_state.xml_sv = None
        st.session_state.xml_rv = None
        st.session_state.xml_bv = None

def unlock_step(step_num: int):
    """Enable and navigate to the next step."""
    st.session_state.step_status[step_num] = True
    st.session_state.current_step = step_num
    st.rerun()

# Named callbacks for on_change (avoids lambda issues in widget lifecycle)
def reset_from_1():
    reset_state_from(1)

def reset_from_3():
    reset_state_from(3)

def reset_from_4():
    reset_state_from(4)

init_session()

# ==========================================
# HELPER FUNCTIONS
# ==========================================
def read_bank_file(file, profile_dict: dict) -> Tuple[pd.DataFrame, int]:
    """Reads file, dynamically detects the true header row past metadata/letterhead, and reslices."""
    is_csv = file.name.endswith('.csv')
    raw_df = pd.read_csv(file, header=None) if is_csv else pd.read_excel(file, header=None)

    flattened_synonyms = [re.sub(r'[.:]', '', syn).lower().strip() for syns in profile_dict.values() for syn in syns]
    best_row_idx = 0
    best_match_count = 0

    for idx, row in raw_df.head(HEADER_SCAN_DEPTH).iterrows():
        match_count = 0
        for cell in row.dropna().astype(str):
            cell_clean = re.sub(r'[.:]', '', str(cell)).lower().strip()
            if not cell_clean: 
                continue
            best_score = max([fuzz.token_set_ratio(cell_clean, syn) for syn in flattened_synonyms])
            if best_score >= FUZZY_MATCH_THRESHOLD:
                match_count += 1

        if match_count > best_match_count:
            best_match_count = match_count
            best_row_idx = idx

    if best_match_count >= 2:
        new_header = raw_df.iloc[best_row_idx]
        df = raw_df.iloc[best_row_idx + 1:].copy()
        df.columns = new_header.astype(str)
        df = df.dropna(how='all').reset_index(drop=True)
        return df, best_row_idx

    file.seek(0)
    df = pd.read_csv(file) if is_csv else pd.read_excel(file)
    return df, 0

def parse_date(date_series: pd.Series) -> pd.Series:
    """Safely parse dates handling string formats and Excel serial integers with bounding safety."""
    res = pd.Series(index=date_series.index, dtype='datetime64[ns]')

    numeric_mask = pd.to_numeric(date_series, errors='coerce').notna()
    if numeric_mask.any():
        dates = pd.to_datetime('1899-12-30') + pd.to_timedelta(pd.to_numeric(date_series[numeric_mask]), unit='D')
        min_date = pd.Timestamp('2000-01-01')
        max_date = pd.Timestamp.now() + pd.Timedelta(days=365)
        dates = dates.where((dates >= min_date) & (dates <= max_date), pd.NaT)
        res[numeric_mask] = dates

    if (~numeric_mask).any():
        res[~numeric_mask] = pd.to_datetime(date_series[~numeric_mask], dayfirst=True, errors='coerce')

    return res

def clean_amount(val: Any) -> float:
    if pd.isna(val): 
        return 0.0
    val_str = str(val).replace(',', '').replace('₹', '').strip()
    try:
        return float(val_str)
    except ValueError:
        return 0.0

def xml_safe(text: Any) -> str:
    """Coerce a value to a clean string for ElementTree.
    NOTE: Do NOT pre-escape here — ElementTree escapes &, <, > automatically
    on serialization. Pre-escaping caused double-escaping (e.g. '&amp;amp;')."""
    if pd.isna(text):
        return ""
    return str(text).strip()

def detect_columns(df: pd.DataFrame, profile_dict: dict) -> dict:
    """Fuzzy match dataframe columns using token_set_ratio with noise removal."""
    col_map = {}
    df_cols_clean = [re.sub(r'[.:]', '', str(c)).lower().strip() for c in df.columns]
    used_idx = set()

    for std_col, synonyms in profile_dict.items():
        best_match = None
        best_score = 0
        best_idx = -1

        for syn in synonyms:
            syn_clean = re.sub(r'[.:]', '', syn).lower().strip()
            for i, col_str in enumerate(df_cols_clean):
                score = fuzz.token_set_ratio(syn_clean, col_str)
                if score > best_score and score >= FUZZY_MATCH_THRESHOLD:
                    if i not in used_idx:
                        best_score = score
                        best_match = df.columns[i]
                        best_idx = i

        if best_match is not None:
            col_map[std_col] = best_match
            used_idx.add(best_idx)

    return col_map

def clean_bank_statement(df: pd.DataFrame, col_map: dict) -> pd.DataFrame:
    """Clean, normalize, and structurally deduplicate bank statement data."""
    has_w = 'Withdrawal' in col_map
    has_d = 'Deposit' in col_map
    if (has_w and not has_d) or (has_d and not has_w):
        raise ValueError(f"Found '{'Withdrawal' if has_w else 'Deposit'}' column but missing its paired counterpart. Automatic extraction aborted to prevent data loss.")

    inv_map = {v: k for k, v in col_map.items()}
    cleaned_df = df.rename(columns=inv_map)

    if 'Date' in cleaned_df.columns:
        cleaned_df = cleaned_df.dropna(subset=['Date'])
        cleaned_df['DateObj'] = parse_date(cleaned_df['Date'])
        cleaned_df = cleaned_df.dropna(subset=['DateObj'])
        cleaned_df['Date'] = cleaned_df['DateObj'].dt.strftime('%d-%m-%Y')
    else:
        raise ValueError("No viable Date column detected. Cannot proceed.")

    if 'Amount' in cleaned_df.columns and 'CR_DR' in cleaned_df.columns:
        cleaned_df['Parsed_Amt'] = cleaned_df['Amount'].apply(clean_amount)
        cleaned_df['Debit'] = np.where(cleaned_df['CR_DR'].astype(str).str.upper().str.contains('DR'), cleaned_df['Parsed_Amt'], 0.0)
        cleaned_df['Credit'] = np.where(cleaned_df['CR_DR'].astype(str).str.upper().str.contains('CR'), cleaned_df['Parsed_Amt'], 0.0)
    elif 'Withdrawal' in cleaned_df.columns and 'Deposit' in cleaned_df.columns:
        cleaned_df['Debit'] = cleaned_df['Withdrawal'].apply(clean_amount)
        cleaned_df['Credit'] = cleaned_df['Deposit'].apply(clean_amount)
    elif 'Amount' in cleaned_df.columns:
        cleaned_df['Parsed_Amt'] = cleaned_df['Amount'].apply(clean_amount)
        cleaned_df['Debit'] = cleaned_df['Parsed_Amt'].apply(lambda x: abs(x) if x < 0 else 0.0)
        cleaned_df['Credit'] = cleaned_df['Parsed_Amt'].apply(lambda x: x if x > 0 else 0.0)
    else:
        cleaned_df['Debit'] = 0.0
        cleaned_df['Credit'] = 0.0

    if 'Narration' in cleaned_df.columns:
        cleaned_df['Narration'] = cleaned_df['Narration'].astype(str).str.strip().str.upper()
        cleaned_df = cleaned_df[~cleaned_df['Narration'].str.contains('TOTAL|OPENING BALANCE|CLOSING BALANCE', na=False)]
    else:
        cleaned_df['Narration'] = "UNKNOWN"

    cleaned_df['RefNo'] = cleaned_df['RefNo'] if 'RefNo' in cleaned_df.columns else ""

    # Deduplication Step 1: Exact matches
    initial_len = len(cleaned_df)
    cleaned_df = cleaned_df.drop_duplicates(subset=['Date', 'Narration', 'Debit', 'Credit', 'RefNo']).copy()
    if len(cleaned_df) < initial_len:
        log_audit(f"Dropped {initial_len - len(cleaned_df)} exact duplicate bank rows.")

    # Deduplication Step 2: Fuzzy matches on Same Date + Amount + highly similar Narration
    cleaned_df['Amt_Total'] = cleaned_df['Debit'] + cleaned_df['Credit']
    duplicates_to_drop = set()
    grouped = cleaned_df.groupby(['Date', 'Amt_Total'])

    for _, group in grouped:
        if len(group) > 1:
            indices = group.index.tolist()
            for i in range(len(indices)):
                for j in range(i + 1, len(indices)):
                    idx1, idx2 = indices[i], indices[j]
                    if idx2 in duplicates_to_drop: 
                        continue
                    if fuzz.token_set_ratio(str(group.loc[idx1, 'Narration']), str(group.loc[idx2, 'Narration'])) >= FUZZY_DEDUP_THRESHOLD:
                        duplicates_to_drop.add(idx2)

    if duplicates_to_drop:
        cleaned_df = cleaned_df.drop(index=list(duplicates_to_drop))
        log_audit(f"Dropped {len(duplicates_to_drop)} fuzzy duplicate bank transactions based on Date+Amount+Narration similarity.")

    return cleaned_df[['Date', 'Narration', 'RefNo', 'Debit', 'Credit', 'DateObj']].reset_index(drop=True)

def map_ledgers(bank_df: pd.DataFrame, master_mapping: pd.DataFrame) -> pd.DataFrame:
    """Use RapidFuzz to map narrations to ledgers without mutating input."""
    result_df = bank_df.copy()
    master_dict = dict(zip(master_mapping['Narration'].astype(str).str.upper(), master_mapping['Ledger Name']))
    master_keys = list(master_dict.keys())

    unique_narrations = result_df['Narration'].unique()
    mapping_results = {}

    for narration in unique_narrations:
        match = process.extractOne(narration, master_keys, scorer=fuzz.token_set_ratio)
        if match and match[1] >= FUZZY_LEDGER_THRESHOLD:
            mapping_results[narration] = master_dict[match[0]]
        else:
            mapping_results[narration] = "Suspense Account"

    result_df['Suggested Ledger'] = result_df['Narration'].map(mapping_results)
    result_df['Editable Ledger'] = result_df['Suggested Ledger']
    log_audit("AI Ledger Mapping executed.")
    return result_df

def validate_sales_data(df: pd.DataFrame) -> Tuple[Optional[pd.DataFrame], List[dict]]:
    """Validate book sales, returning (cleaned dataframe, violation warnings)."""
    warnings = []
    required = ['Date', 'Invoice Number', 'Invoice Amount']
    missing = [c for c in required if c not in df.columns]
    if missing:
        warnings.append({"Type": "Missing Columns", "Detail": f"Fatal Missing Columns: {', '.join(missing)}"})
        return None, warnings

    df = df.dropna(subset=['Date', 'Invoice Amount'], how='all').copy()

    blank_inv = df['Invoice Number'].isna() | (df['Invoice Number'].astype(str).str.strip() == '')
    if blank_inv.any():
        warnings.append({"Type": "Blank Invoice", "Detail": f"Dropped {blank_inv.sum()} rows with blank invoice numbers."})
        df = df[~blank_inv]

    df['DateObj'] = parse_date(df['Date'])
    invalid_dates = df['DateObj'].isna().sum()
    if invalid_dates > 0:
        warnings.append({"Type": "Invalid Dates", "Detail": f"Dropped {invalid_dates} rows with unparseable dates."})
        df = df.dropna(subset=['DateObj'])

    df['Date'] = df['DateObj'].dt.strftime('%d-%m-%Y')
    df['Invoice Amount'] = df['Invoice Amount'].apply(clean_amount)

    neg_amts = (df['Invoice Amount'] < 0).sum()
    if neg_amts > 0: 
        warnings.append({"Type": "Negative Amounts", "Detail": f"Found {neg_amts} invoices with negative amounts."})

    dups = df.duplicated(subset=['Invoice Number']).sum()
    if dups > 0:
        warnings.append({"Type": "Duplicate Invoices", "Detail": f"Found {dups} duplicate invoices. Keeping first occurrence."})
        df = df.drop_duplicates(subset=['Invoice Number'])

    log_audit(f"Validated Book Sales Data. Loaded {len(df)} invoices.")
    return df, warnings

def generate_reconciliation(sales_df: pd.DataFrame, bank_df: pd.DataFrame) -> pd.DataFrame:
    """Generate date-wise reconciliation."""
    sales_daily = sales_df.groupby('DateObj')['Invoice Amount'].sum().reset_index().rename(columns={'Invoice Amount': 'Book Sales'})
    bank_daily = bank_df.groupby('DateObj')['Credit'].sum().reset_index().rename(columns={'Credit': 'Bank Collection'})

    recon_df = pd.merge(sales_daily, bank_daily, on='DateObj', how='outer').fillna(0)
    recon_df['Difference'] = recon_df['Book Sales'] - recon_df['Bank Collection']
    recon_df['Date'] = recon_df['DateObj'].dt.strftime('%d-%m-%Y')
    return recon_df.sort_values('DateObj').reset_index(drop=True)[['Date', 'DateObj', 'Book Sales', 'Bank Collection', 'Difference']]

def smart_invoice_adjustment(sales_df: pd.DataFrame, bank_df: pd.DataFrame) -> Tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    """
    Optimized Iterative Algorithm for ±1 Day Invoice Adjustments.
    Resolves the 'Greedy sub-optimality' issue by calculating day-level scarcity constraints 
    and actively pulling from available surplus days first.
    """
    adj_sales = sales_df.copy()
    adj_sales['_num_sort'] = adj_sales['Invoice Number'].astype(str).str.extract(r'(\d+)').astype(float).fillna(0)
    adj_sales = adj_sales.sort_values(['_num_sort', 'Invoice Number']).drop(columns=['_num_sort'])

    log = []
    moved_invoices = set()

    for _ in range(MAX_ADJUSTMENT_ITERATIONS):
        recon = generate_reconciliation(adj_sales, bank_df)
        neg_days = recon[recon['Difference'] < -FLOAT_TOLERANCE].copy()

        if neg_days.empty:
            break

        # Prioritize the days with the LEAST available adjacent capacity (resolve hardest constraints first)
        neg_days['Available_Adjacent'] = 0.0
        for idx, day_row in neg_days.iterrows():
            current_date = day_row['DateObj']
            candidates = adj_sales[
                (adj_sales['DateObj'].isin([current_date - pd.Timedelta(days=1), current_date + pd.Timedelta(days=1)])) & 
                (~adj_sales['Invoice Number'].isin(moved_invoices))
            ]
            neg_days.at[idx, 'Available_Adjacent'] = candidates['Invoice Amount'].sum()

        neg_days = neg_days.sort_values('Available_Adjacent', ascending=True)
        progress_made = False
        surplus_map = recon.set_index('DateObj')['Difference'].to_dict()

        for _, day_row in neg_days.iterrows():
            current_date = day_row['DateObj']
            deficit = abs(day_row['Difference'])

            candidates = adj_sales[
                (adj_sales['DateObj'].isin([current_date - pd.Timedelta(days=1), current_date + pd.Timedelta(days=1)])) & 
                (~adj_sales['Invoice Number'].isin(moved_invoices))
            ].copy()

            if candidates.empty:
                continue

            # Score candidates: Prefer taking from days that ALREADY have a surplus.
            # Then by larger amount to minimize total shifted items.
            def score_candidate(row):
                src_surplus = surplus_map.get(row['DateObj'], 0)
                has_surplus = 1 if src_surplus > FLOAT_TOLERANCE else 0
                return (has_surplus, row['Invoice Amount'])

            candidates['score'] = candidates.apply(score_candidate, axis=1)
            candidates = candidates.sort_values(['score', 'Invoice Amount'], ascending=[False, False])

            for idx, row in candidates.iterrows():
                if deficit <= FLOAT_TOLERANCE: 
                    break
                amt = row['Invoice Amount']
                if amt <= 0: 
                    continue

                old_date = row['DateObj']
                # GUARD: never push the SOURCE day negative while fixing this day.
                # Without this cap, fixing one deficit can cascade a new deficit.
                if surplus_map.get(old_date, 0) - amt < -FLOAT_TOLERANCE:
                    continue
                adj_sales.at[idx, 'DateObj'] = current_date
                adj_sales.at[idx, 'Date'] = current_date.strftime('%d-%m-%Y')
                moved_invoices.add(row['Invoice Number'])

                deficit -= amt
                surplus_map[old_date] = surplus_map.get(old_date, 0) - amt
                surplus_map[current_date] = surplus_map.get(current_date, 0) + amt

                log.append({
                    'Invoice Number': row['Invoice Number'],
                    'Old Date': old_date.strftime('%d-%m-%Y'),
                    'New Date': current_date.strftime('%d-%m-%Y'),
                    'Amount': amt,
                    'Reason': f"Optimized shift to clear deficit on {current_date.strftime('%d-%m-%Y')}"
                })
                progress_made = True

            if progress_made:
                break # Re-evaluate global state after making progress

        if not progress_made:
            break

    final_recon = generate_reconciliation(adj_sales, bank_df)
    final_neg_days = final_recon[final_recon['Difference'] < -FLOAT_TOLERANCE]

    unresolvable = []
    for _, un_row in final_neg_days.iterrows():
        unresolvable.append({
            'Date': un_row['DateObj'].strftime('%d-%m-%Y'),
            'Remaining Deficit': round(abs(un_row['Difference']), 2),
            'Reason': "Mathematically unresolvable within ±1 day constraint (insufficient capacity)"
        })

    log_audit(f"Executed Smart Invoice Adjustment. Shifted {len(log)} invoices. {len(unresolvable)} days remained unresolved.")
    return adj_sales, pd.DataFrame(log), pd.DataFrame(unresolvable)

def create_vouchers(adj_sales_df: pd.DataFrame, recon_df: pd.DataFrame, bank_df: pd.DataFrame) -> Tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    """Generate voucher dataframes with strict sequencing."""
    sv = adj_sales_df.copy()
    sv['Voucher Type'] = 'Sales'
    sv['Voucher No'] = ['SLS-' + str(i+1) for i in range(len(sv))]
    sv['Customer'] = sv.get('Customer Name', 'Cash Customer')
    sv['Sales Ledger'] = 'Sales A/c'
    sv['Narration'] = "Being goods sold vide Invoice No " + sv['Invoice Number'].astype(str)

    rv = recon_df[recon_df['Difference'] > 0].copy()
    rv['Voucher Type'] = 'Receipt'
    rv['Voucher No'] = ['RCPT-' + str(i+1) for i in range(len(rv))]
    rv['Cash Ledger'] = 'Cash'
    rv['Customer Ledger'] = 'Cash Customer'
    rv['Amount'] = rv['Difference']
    rv['Narration'] = "Being cash sales collected for the day"

    bv = bank_df.copy()
    bv['Voucher No'] = ['BNK-' + str(i+1) for i in range(len(bv))]
    bv['Voucher Type'] = bv.apply(lambda x: 'Receipt' if x['Credit'] > 0 else 'Payment', axis=1)
    bv['Ledger'] = bv['Editable Ledger']
    bv['Amount'] = bv['Debit'] + bv['Credit']
    bv['Bank Ledger'] = 'Main Bank A/c'

    log_audit("Vouchers generated (Sales, Receipt, Bank).")
    return sv, rv, bv

def generate_tally_xml(voucher_df: pd.DataFrame, vch_cat: str, company_name: str) -> str:
    """Generate highly-optimized & validated Tally XML directly into a memory buffer."""
    envelope = ET.Element("ENVELOPE")
    header = ET.SubElement(envelope, "HEADER")
    ET.SubElement(header, "TALLYREQUEST").text = "Import Data"

    body = ET.SubElement(envelope, "BODY")
    importdata = ET.SubElement(body, "IMPORTDATA")
    reqdesc = ET.SubElement(importdata, "REQUESTDESC")
    ET.SubElement(reqdesc, "REPORTNAME").text = "Vouchers"
    sv_node = ET.SubElement(reqdesc, "STATICVARIABLES")
    ET.SubElement(sv_node, "SVCURRENTCOMPANY").text = xml_safe(company_name)

    reqdata = ET.SubElement(importdata, "REQUESTDATA")

    for _, row in voucher_df.iterrows():
        # Tally Prime requires ONE TALLYMESSAGE wrapper PER voucher for reliable import
        tallymsg = ET.SubElement(reqdata, "TALLYMESSAGE", {"xmlns:UDF": "TallyUDF"})
        vtype = xml_safe(row.get('Voucher Type', 'Journal'))
        voucher = ET.SubElement(tallymsg, "VOUCHER", {"VCHTYPE": vtype, "ACTION": "Create"})

        raw_date = row.get('DateObj')
        date_str = raw_date.strftime('%Y%m%d') if pd.notna(raw_date) else ""

        ET.SubElement(voucher, "DATE").text = date_str
        ET.SubElement(voucher, "EFFECTIVEDATE").text = date_str
        ET.SubElement(voucher, "VOUCHERTYPENAME").text = vtype
        ET.SubElement(voucher, "VOUCHERNUMBER").text = xml_safe(row.get('Voucher No', row.get('Invoice Number', '')))
        ET.SubElement(voucher, "NARRATION").text = xml_safe(row.get('Narration', ''))

        if vch_cat == 'Sales':
            party = xml_safe(row.get('Customer', 'Cash Customer'))
            sales = xml_safe(row.get('Sales Ledger', 'Sales A/c'))
            amt = float(row.get('Invoice Amount', 0))

            ET.SubElement(voucher, "PARTYLEDGERNAME").text = party
            e1 = ET.SubElement(voucher, "ALLLEDGERENTRIES.LIST")
            ET.SubElement(e1, "LEDGERNAME").text = party
            ET.SubElement(e1, "ISDEEMEDPOSITIVE").text = "Yes"
            ET.SubElement(e1, "AMOUNT").text = f"-{amt:.2f}"

            e2 = ET.SubElement(voucher, "ALLLEDGERENTRIES.LIST")
            ET.SubElement(e2, "LEDGERNAME").text = sales
            ET.SubElement(e2, "ISDEEMEDPOSITIVE").text = "No"
            ET.SubElement(e2, "AMOUNT").text = f"{amt:.2f}"

        elif vch_cat == 'Receipt':
            cash = xml_safe(row.get('Cash Ledger', 'Cash'))
            cust = xml_safe(row.get('Customer Ledger', 'Cash Customer'))
            amt = float(row.get('Amount', 0))

            ET.SubElement(voucher, "PARTYLEDGERNAME").text = cash
            e1 = ET.SubElement(voucher, "ALLLEDGERENTRIES.LIST")
            ET.SubElement(e1, "LEDGERNAME").text = cash
            ET.SubElement(e1, "ISDEEMEDPOSITIVE").text = "Yes"
            ET.SubElement(e1, "AMOUNT").text = f"-{amt:.2f}"

            e2 = ET.SubElement(voucher, "ALLLEDGERENTRIES.LIST")
            ET.SubElement(e2, "LEDGERNAME").text = cust
            ET.SubElement(e2, "ISDEEMEDPOSITIVE").text = "No"
            ET.SubElement(e2, "AMOUNT").text = f"{amt:.2f}"

        elif vch_cat == 'Bank':
            bank = xml_safe(row.get('Bank Ledger', 'Bank A/c'))
            party = xml_safe(row.get('Ledger', 'Suspense Account'))
            amt = float(row.get('Amount', 0))
            is_receipt = row.get('Credit', 0) > 0

            ET.SubElement(voucher, "PARTYLEDGERNAME").text = bank
            if is_receipt:
                e1 = ET.SubElement(voucher, "ALLLEDGERENTRIES.LIST")
                ET.SubElement(e1, "LEDGERNAME").text = bank
                ET.SubElement(e1, "ISDEEMEDPOSITIVE").text = "Yes"
                ET.SubElement(e1, "AMOUNT").text = f"-{amt:.2f}"

                e2 = ET.SubElement(voucher, "ALLLEDGERENTRIES.LIST")
                ET.SubElement(e2, "LEDGERNAME").text = party
                ET.SubElement(e2, "ISDEEMEDPOSITIVE").text = "No"
                ET.SubElement(e2, "AMOUNT").text = f"{amt:.2f}"
            else:
                e1 = ET.SubElement(voucher, "ALLLEDGERENTRIES.LIST")
                ET.SubElement(e1, "LEDGERNAME").text = party
                ET.SubElement(e1, "ISDEEMEDPOSITIVE").text = "Yes"
                ET.SubElement(e1, "AMOUNT").text = f"-{amt:.2f}"

                e2 = ET.SubElement(voucher, "ALLLEDGERENTRIES.LIST")
                ET.SubElement(e2, "LEDGERNAME").text = bank
                ET.SubElement(e2, "ISDEEMEDPOSITIVE").text = "No"
                ET.SubElement(e2, "AMOUNT").text = f"{amt:.2f}"

    xml_io = io.BytesIO()
    tree = ET.ElementTree(envelope)
    tree.write(xml_io, encoding='utf-8', xml_declaration=True)
    xml_str = xml_io.getvalue().decode('utf-8')

    ET.fromstring(xml_str.encode('utf-8')) # Validation check
    log_audit(f"Generated {vch_cat} XML successfully.")
    return xml_str

def render_table_with_filters(df: pd.DataFrame, key_prefix: str = ""):
    """Render a dataframe with global keyword search plus structured filters
    (date range, amount range, and categorical filters for Ledger / Voucher Type / Customer)."""
    if df is None or df.empty:
        st.info("No data available to display.")
        return

    kp = key_prefix or f"s{st.session_state.current_step}"
    filtered_df = df.copy()

    with st.expander("🔍 Search & Filters", expanded=False):
        query = st.text_input("Keyword search (Narration / Ledger / Invoice / Voucher / any column)",
                              key=f"q_{kp}")
        fc1, fc2, fc3 = st.columns(3)

        # Date range filter
        if 'DateObj' in filtered_df.columns and filtered_df['DateObj'].notna().any():
            dmin = filtered_df['DateObj'].min().date()
            dmax = filtered_df['DateObj'].max().date()
            with fc1:
                dr = st.date_input("Date range", value=(dmin, dmax),
                                   min_value=dmin, max_value=dmax, key=f"dr_{kp}")
            if isinstance(dr, (list, tuple)) and len(dr) == 2:
                filtered_df = filtered_df[
                    (filtered_df['DateObj'].dt.date >= dr[0]) &
                    (filtered_df['DateObj'].dt.date <= dr[1])
                ]

        # Amount range filter (first numeric amount-like column found)
        amt_col = next((c for c in ['Amount', 'Invoice Amount', 'Credit', 'Debit'] if c in filtered_df.columns), None)
        if amt_col is not None and pd.to_numeric(filtered_df[amt_col], errors='coerce').notna().any():
            vals = pd.to_numeric(filtered_df[amt_col], errors='coerce').fillna(0)
            lo, hi = float(vals.min()), float(vals.max())
            if hi > lo:
                with fc2:
                    ar = st.slider(f"{amt_col} range", lo, hi, (lo, hi), key=f"ar_{kp}")
                filtered_df = filtered_df[(vals >= ar[0]) & (vals <= ar[1])]

        # Categorical filters
        with fc3:
            for cat_col in ['Editable Ledger', 'Ledger', 'Voucher Type', 'Customer']:
                if cat_col in filtered_df.columns:
                    opts = sorted(filtered_df[cat_col].dropna().astype(str).unique().tolist())
                    if 1 < len(opts) <= 200:
                        sel = st.multiselect(cat_col, opts, key=f"cat_{cat_col}_{kp}")
                        if sel:
                            filtered_df = filtered_df[filtered_df[cat_col].astype(str).isin(sel)]

    if query:
        mask = filtered_df.astype(str).apply(lambda x: x.str.contains(query, case=False, na=False, regex=False)).any(axis=1)
        filtered_df = filtered_df[mask]

    st.caption(f"Showing {len(filtered_df)} of {len(df)} rows")
    st.dataframe(filtered_df.drop(columns=['DateObj'], errors='ignore'), use_container_width=True)

# ==========================================
# GLOBAL DASHBOARD
# ==========================================
st.markdown('<div class="main-header">AI Bank Reconciliation & XML Generator</div>', unsafe_allow_html=True)

with st.expander("📊 Global Summary Dashboard", expanded=False):
    c1, c2, c3, c4, c5 = st.columns(5)
    c1.metric("Bank Debit", f"₹ {st.session_state.cleaned_bank['Debit'].sum():,.2f}" if st.session_state.cleaned_bank is not None else "-")
    c2.metric("Bank Credit", f"₹ {st.session_state.cleaned_bank['Credit'].sum():,.2f}" if st.session_state.cleaned_bank is not None else "-")
    c3.metric("Book Sales", f"₹ {st.session_state.cleaned_sales['Invoice Amount'].sum():,.2f}" if st.session_state.cleaned_sales is not None else "-")

    cash_sales = "-"
    if st.session_state.recon is not None:
        cash_sales = f"₹ {st.session_state.recon.loc[st.session_state.recon['Difference'] > 0, 'Difference'].sum():,.2f}"
    c4.metric("Cash Sales", cash_sales)

    suspense = (st.session_state.ledger_map['Editable Ledger'] == 'Suspense Account').sum() if st.session_state.ledger_map is not None else "-"
    c5.metric("Suspense", suspense)

    st.markdown("---")
    d1, d2, d3, d4, d5 = st.columns(5)
    d1.metric("Sales Vouchers", len(st.session_state.sv) if st.session_state.sv is not None else "-")
    d2.metric("Receipt Vouchers", len(st.session_state.rv) if st.session_state.rv is not None else "-")
    d3.metric("Bank Vouchers", len(st.session_state.bv) if st.session_state.bv is not None else "-")
    xml_ready = sum([1 for x in [st.session_state.xml_sv, st.session_state.xml_rv, st.session_state.xml_bv] if x is not None])
    d4.metric("XML Files", xml_ready)

with st.expander("📜 Audit Log", expanded=False):
    if st.session_state.audit_log:
        for entry in reversed(st.session_state.audit_log):
            st.text(entry)
    else:
        st.write("No actions recorded yet.")

st.progress(st.session_state.current_step / 11.0)
st.markdown("---")

# ==========================================
# SIDEBAR NAVIGATION & SETTINGS
# ==========================================
st.sidebar.title("Workflow")
steps_names = [
    "1. Upload Bank", "2. Clean Bank", "3. Ledger Map", "4. Upload Sales", 
    "5. Reconcile", "6. Smart Invoice Adj.", "7. Sales Vouchers", 
    "8. Receipt Vouchers", "9. Bank Vouchers", "10. Gen Tally XML", "11. Downloads"
]

for i, name in enumerate(steps_names, 1):
    disabled = not st.session_state.step_status[i]
    if st.sidebar.button(name, disabled=disabled, use_container_width=True, 
                         type="primary" if st.session_state.current_step == i else "secondary"):
        st.session_state.current_step = i
        st.rerun()

st.sidebar.markdown("---")
st.sidebar.subheader("Configuration")
st.session_state.company_name = st.sidebar.text_input("Tally Company Name", st.session_state.company_name)

# ==========================================
# WORKFLOW STEPS
# ==========================================
step = st.session_state.current_step

# --- STEP 1 ---
if step == 1:
    st.markdown('<div class="step-title">Step 1: Upload Bank Statement</div>', unsafe_allow_html=True)

    bank_profile = st.selectbox("Bank Format Profile", list(BANK_PROFILES.keys()), index=0, 
                                help="Select specific bank format for exact mappings, or Auto-Detect for fuzzy logic.")
    st.session_state.bank_profile = bank_profile

    file = st.file_uploader("Upload Bank Export (.xlsx, .xls, .csv)", type=['xlsx', 'xls', 'csv'], on_change=reset_from_1)

    if file:
        try:
            profile_dict = BANK_PROFILES[bank_profile]
            df, header_row = read_bank_file(file, profile_dict)
            st.session_state.raw_bank = df

            st.success(f"File ingested successfully. Auto-detected data header at row index {header_row}.")
            log_audit(f"Uploaded Bank Statement. Profile: {bank_profile}.")
            st.dataframe(df.head())

            if st.button("Proceed to Cleaning"):
                unlock_step(2)
        except Exception as e:
            st.error(f"Failed to read file: {str(e)}")

# --- STEP 2 ---
elif step == 2:
    st.markdown('<div class="step-title">Step 2: Clean Bank Statement</div>', unsafe_allow_html=True)
    if st.session_state.raw_bank is not None:
        try:
            with st.spinner("Applying AI heuristics & deduplication..."):
                profile_dict = BANK_PROFILES.get(st.session_state.get('bank_profile', "Auto-Detect"), EXPECTED_COLUMNS)
                col_map = detect_columns(st.session_state.raw_bank, profile_dict)
                st.write("**Detected Columns:**", col_map)

                cleaned = clean_bank_statement(st.session_state.raw_bank, col_map)

                c1, c2 = st.columns(2)
                c1.metric("Rows Cleaned", len(cleaned))
                c2.metric("Total Deposits", f"₹ {cleaned['Credit'].sum():,.2f}")

                render_table_with_filters(cleaned, key_prefix="clean_bank")

                if st.button("Confirm & Proceed to Ledger Mapping"):
                    st.session_state.cleaned_bank = cleaned
                    unlock_step(3)
        except Exception as e:
            st.error(f"Cleaning Engine Failed: {str(e)}")

# --- STEP 3 ---
elif step == 3:
    st.markdown('<div class="step-title">Step 3: Ledger Mapping</div>', unsafe_allow_html=True)

    # --- 3A. Optional: learn from previous accounting data ---
    with st.expander("📚 Learn from Previous Accounting Data (optional)", expanded=st.session_state.ledger_map is None):
        file = st.file_uploader("Upload Previous Tally Data (Narration + Ledger Name)",
                                type=['xlsx', 'xls', 'csv'], on_change=reset_from_3)
        col1, col2, col3 = st.columns(3)

        if file:
            try:
                mdf = pd.read_csv(file) if file.name.endswith('.csv') else pd.read_excel(file)
                if 'Narration' not in mdf.columns or 'Ledger Name' not in mdf.columns:
                    st.error("Missing required columns: 'Narration', 'Ledger Name'")
                else:
                    with col1:
                        if st.button("Run Fuzzy Mapping"):
                            for l in mdf['Ledger Name'].dropna().unique():
                                if l not in st.session_state.known_ledgers:
                                    st.session_state.known_ledgers.append(l)
                            mapped = map_ledgers(st.session_state.cleaned_bank, mdf)
                            st.session_state.base_ledger_map = mapped.copy()
                            st.session_state.ledger_map = mapped
                            st.rerun()
            except Exception as e:
                st.error(f"Fuzzy Match Failed: {str(e)}")

        with col2:
            if st.session_state.ledger_map is None:
                if st.button("Skip — Start Fresh (all Suspense)"):
                    fresh = st.session_state.cleaned_bank.copy()
                    fresh['Suggested Ledger'] = 'Suspense Account'
                    fresh['Editable Ledger'] = 'Suspense Account'
                    st.session_state.base_ledger_map = fresh.copy()
                    st.session_state.ledger_map = fresh
                    log_audit("Started ledger mapping fresh (no prior data).")
                    st.rerun()

        with col3:
            if st.session_state.base_ledger_map is not None:
                if st.button("Reset Manual Edits"):
                    st.session_state.ledger_map = st.session_state.base_ledger_map.copy()
                    log_audit("Reset manual ledger edits to base mapping.")
                    st.rerun()

    if st.session_state.ledger_map is not None:
        lm = st.session_state.ledger_map

        # --- 3B. Bulk Rule Assignment: map many rows in one click ---
        st.write("### ⚡ Bulk Assign by Rule")
        st.caption("Type a keyword found in the narration (e.g. 'UPI SETTLEMENT', 'CASH DEPOSIT'), "
                   "pick or type a ledger, and apply to every matching row at once.")

        b1, b2, b3, b4 = st.columns([3, 2, 3, 2])
        with b1:
            kw = st.text_input("Narration contains", key="bulk_kw")
        with b2:
            txn_side = st.selectbox("Side", ["Any", "Credit only", "Debit only"], key="bulk_side")
        with b3:
            ledger_choice = st.selectbox("Assign ledger", ["« Type new ledger »"] + st.session_state.known_ledgers,
                                         key="bulk_ledger_sel")
            if ledger_choice == "« Type new ledger »":
                target_ledger = st.text_input("New ledger name", key="bulk_ledger_new").strip()
            else:
                target_ledger = ledger_choice
        with b4:
            only_suspense = st.checkbox("Only unmapped rows", value=True, key="bulk_only_susp",
                                        help="Apply only to rows still on Suspense Account")

        if kw:
            mask = lm['Narration'].astype(str).str.contains(kw, case=False, na=False, regex=False)
            if txn_side == "Credit only":
                mask &= lm['Credit'] > 0
            elif txn_side == "Debit only":
                mask &= lm['Debit'] > 0
            if only_suspense:
                mask &= lm['Editable Ledger'] == 'Suspense Account'

            n_match = int(mask.sum())
            st.info(f"**{n_match}** row(s) match this rule.")
            if n_match > 0:
                with st.expander("Preview matching rows"):
                    st.dataframe(lm.loc[mask, ['Date', 'Narration', 'Debit', 'Credit', 'Editable Ledger']],
                                 use_container_width=True)
                if target_ledger and st.button(f"✅ Apply '{target_ledger}' to {n_match} row(s)", type="primary"):
                    lm.loc[mask, 'Editable Ledger'] = target_ledger
                    if target_ledger not in st.session_state.known_ledgers:
                        st.session_state.known_ledgers.append(target_ledger)
                    log_audit(f"Bulk-assigned '{target_ledger}' to {n_match} rows matching '{kw}' ({txn_side}).")
                    st.rerun()

        # --- 3C. Group view: one narration pattern = one decision ---
        with st.expander("🧩 Assign by Narration Group (fastest for repeating entries)"):
            grp = (lm.assign(_n=lm['Narration'].astype(str).str.replace(r'\d', '', regex=True).str.strip())
                     .groupby('_n')
                     .agg(Rows=('Narration', 'size'),
                          Sample=('Narration', 'first'),
                          Total_Credit=('Credit', 'sum'),
                          Total_Debit=('Debit', 'sum'),
                          Current=('Editable Ledger', lambda s: s.mode().iat[0] if len(s) else ''))
                     .reset_index())
            grp = grp.sort_values('Rows', ascending=False)
            for _, g in grp.head(30).iterrows():
                gc1, gc2, gc3 = st.columns([5, 3, 2])
                gc1.write(f"**{g['Sample'][:60]}** — {g['Rows']} rows "
                          f"(Cr ₹{g['Total_Credit']:,.0f} / Dr ₹{g['Total_Debit']:,.0f})")
                sel_key = f"grp_sel_{hash(g['_n'])}"
                choice = gc2.selectbox("Ledger", ["(keep: " + str(g['Current']) + ")"] + st.session_state.known_ledgers,
                                       key=sel_key, label_visibility="collapsed")
                if gc3.button("Apply", key=f"grp_btn_{hash(g['_n'])}"):
                    if not choice.startswith("(keep"):
                        gmask = lm['Narration'].astype(str).str.replace(r'\d', '', regex=True).str.strip() == g['_n']
                        lm.loc[gmask, 'Editable Ledger'] = choice
                        log_audit(f"Group-assigned '{choice}' to {int(gmask.sum())} rows.")
                        st.rerun()

        # --- 3D. Row-level editing: dropdown or free-text mode ---
        st.write("### ✏️ Review & Edit Individual Rows")
        m1, m2 = st.columns([2, 3])
        with m1:
            edit_mode = st.radio("Ledger column mode", ["Dropdown (existing ledgers)", "Free text (type anything)"],
                                 horizontal=False, key="ledger_edit_mode")
        with m2:
            new_ledger = st.text_input("Quick-add ledger to dropdown:", key="quick_add_ledger")
            if st.button("Add to dropdown") and new_ledger and new_ledger not in st.session_state.known_ledgers:
                st.session_state.known_ledgers.append(new_ledger)
                log_audit(f"Added custom ledger: {new_ledger}")
                st.rerun()

        if edit_mode.startswith("Dropdown"):
            ledger_col_cfg = st.column_config.SelectboxColumn(
                "Ledger Name", options=sorted(st.session_state.known_ledgers), required=True)
        else:
            ledger_col_cfg = st.column_config.TextColumn(
                "Ledger Name", help="Type any ledger name — new names are added automatically", required=True)

        show_only_suspense = st.checkbox("Show only Suspense rows", value=False, key="show_susp_only")
        view_df = lm if not show_only_suspense else lm[lm['Editable Ledger'] == 'Suspense Account']

        edited_df = st.data_editor(
            view_df.drop(columns=['DateObj']),
            column_config={"Editable Ledger": ledger_col_cfg},
            disabled=["Date", "Narration", "RefNo", "Debit", "Credit", "Suggested Ledger"],
            use_container_width=True, key=f"ledger_editor_{edit_mode[:4]}_{show_only_suspense}"
        )

        # Write edits back by index (works even when filtered to Suspense-only view)
        lm.loc[edited_df.index, 'Editable Ledger'] = edited_df['Editable Ledger'].astype(str).str.strip().replace('', 'Suspense Account')
        for l in lm['Editable Ledger'].dropna().unique():
            if l and l not in st.session_state.known_ledgers:
                st.session_state.known_ledgers.append(l)

        # --- Progress metrics ---
        total = len(lm)
        susp = int((lm['Editable Ledger'] == 'Suspense Account').sum())
        p1, p2, p3 = st.columns(3)
        p1.metric("Mapped", total - susp)
        p2.metric("Suspense", susp)
        p3.metric("Progress", f"{(total - susp) / total * 100:.0f}%")
        st.progress((total - susp) / total if total else 0.0)

        if st.button("Lock Mappings & Proceed", type="primary"):
            log_audit(f"Locked Ledger Mappings. {total - susp}/{total} mapped.")
            unlock_step(4)

# --- STEP 4 ---
elif step == 4:
    st.markdown('<div class="step-title">Step 4: Upload Book Sales</div>', unsafe_allow_html=True)
    file = st.file_uploader("Upload Book Sales", type=['xlsx', 'xls', 'csv'], on_change=reset_from_4)

    if file:
        try:
            sdf = pd.read_csv(file) if file.name.endswith('.csv') else pd.read_excel(file)
            cleaned_sdf, warnings = validate_sales_data(sdf)

            if warnings:
                st.markdown('<div class="warning-panel"><b>Validation Warnings Found:</b></div>', unsafe_allow_html=True)
                st.table(pd.DataFrame(warnings))

            if cleaned_sdf is not None:
                st.success("Sales data validated.")
                render_table_with_filters(cleaned_sdf, key_prefix="book_sales")

                if st.button("Proceed to Reconciliation"):
                    st.session_state.cleaned_sales = cleaned_sdf
                    unlock_step(5)
            else:
                st.error("Cannot proceed due to fatal errors above.")

        except Exception as e:
            st.error(f"Sales Validation Failed: {str(e)}")

# --- STEP 5 ---
elif step == 5:
    st.markdown('<div class="step-title">Step 5: Daily Reconciliation</div>', unsafe_allow_html=True)
    try:
        recon = generate_reconciliation(st.session_state.cleaned_sales, st.session_state.ledger_map)
        st.session_state.recon = recon

        st.bar_chart(recon.set_index('Date')[['Book Sales', 'Bank Collection']])

        def highlight_diff(val):
            if val < -FLOAT_TOLERANCE:
                return 'background-color: #FECACA'
            elif val > FLOAT_TOLERANCE:
                return 'background-color: #A7F3D0'
            return ''

        st.dataframe(
            recon.drop(columns=['DateObj']).style.map(highlight_diff, subset=['Difference']),
            use_container_width=True
        )

        if (recon['Difference'] < -FLOAT_TOLERANCE).any():
            st.warning("Negative differences detected. UPI settlement lag adjustment required.")
        else:
            st.success("Reconciliation clean. No negative days.")

        if st.button("Proceed to Smart Adjustment"):
            unlock_step(6)
    except Exception as e:
        st.error(f"Reconciliation Engine Failed: {str(e)}")

# --- STEP 6 ---
elif step == 6:
    st.markdown('<div class="step-title">Step 6: Smart Invoice Date Adjustment</div>', unsafe_allow_html=True)
    st.info("Utilizes an optimized capacity-constrained heuristic to iteratively resolve settlement lags.")

    recon_now = st.session_state.recon
    if recon_now is not None and not (recon_now['Difference'] < -FLOAT_TOLERANCE).any():
        st.success("Reconciliation is already clean — no adjustment required.")
        if st.button("Skip Adjustment & Proceed to Vouchers"):
            st.session_state.adj_sales = st.session_state.cleaned_sales.copy()
            st.session_state.adj_log = pd.DataFrame()
            st.session_state.adj_unres = pd.DataFrame()
            log_audit("Skipped invoice adjustment (reconciliation already balanced).")
            st.rerun()

    if st.button("Execute Adjustment Algorithm"):
        try:
            with st.spinner("Running Optimization Engine..."):
                adj, log, unres = smart_invoice_adjustment(st.session_state.cleaned_sales, st.session_state.ledger_map)
                st.session_state.adj_sales = adj
                st.session_state.adj_log = log
                st.session_state.adj_unres = unres
                st.session_state.recon = generate_reconciliation(adj, st.session_state.ledger_map)
                reset_state_from(6)
            st.success("Adjustment Loop Complete.")
        except Exception as e:
            st.error(f"Optimization Engine Failed: {str(e)}")

    if st.session_state.adj_sales is not None:
        if st.session_state.adj_log is not None and not st.session_state.adj_log.empty:
            with st.expander("Show Adjusted Invoices", expanded=True):
                st.dataframe(st.session_state.adj_log, use_container_width=True)
        if st.session_state.adj_unres is not None and not st.session_state.adj_unres.empty:
            st.error("Some balances could not be mathematically resolved given the dataset capacity & constraints.")
            st.dataframe(st.session_state.adj_unres, use_container_width=True)

        if st.button("Proceed to Voucher Generation"):
            sv, rv, bv = create_vouchers(st.session_state.adj_sales, st.session_state.recon, st.session_state.ledger_map)
            st.session_state.sv, st.session_state.rv, st.session_state.bv = sv, rv, bv
            unlock_step(7)

# --- STEPS 7, 8, 9 ---
elif step in [7, 8, 9]:
    st_names = {7: "Sales Vouchers", 8: "Cash Receipt Vouchers", 9: "Bank Vouchers"}
    st.markdown(f'<div class="step-title">Step {step}: Create {st_names[step]}</div>', unsafe_allow_html=True)

    active_df = {7: st.session_state.sv, 8: st.session_state.rv, 9: st.session_state.bv}[step]
    render_table_with_filters(active_df, key_prefix=f"vouchers_{step}")

    if st.button(f"Proceed to Step {step + 1}"):
        unlock_step(step + 1)

# --- STEP 10 ---
elif step == 10:
    st.markdown('<div class="step-title">Step 10: Generate Tally Prime XML</div>', unsafe_allow_html=True)

    if st.button(f"Generate High-Performance XML for '{st.session_state.company_name}'"):
        with st.spinner("Building and validating XML trees in memory..."):
            try:
                comp = st.session_state.company_name
                st.session_state.xml_sv = generate_tally_xml(st.session_state.sv, 'Sales', comp)
                st.session_state.xml_rv = generate_tally_xml(st.session_state.rv, 'Receipt', comp)
                st.session_state.xml_bv = generate_tally_xml(st.session_state.bv, 'Bank', comp)
                st.success("All XML files dynamically generated and structurally validated!")
                unlock_step(11)
            except ET.ParseError as e:
                st.error(f"XML Validation Error: Malformed XML generated. Detail: {e}")
            except Exception as e:
                st.error(f"XML Builder Failed: {e}")

# --- STEP 11 ---
elif step == 11:
    st.markdown('<div class="step-title">Step 11: Downloads</div>', unsafe_allow_html=True)

    def df_to_bytes(df):
        out = io.BytesIO()
        with pd.ExcelWriter(out, engine='openpyxl') as w:
            df.drop(columns=['DateObj'], errors='ignore').to_excel(w, index=False)
        return out.getvalue()

    c1, c2 = st.columns(2)

    with c1:
        st.write("#### Excel Reports")
        susp_df = None
        if st.session_state.ledger_map is not None:
            susp_df = st.session_state.ledger_map[
                st.session_state.ledger_map['Editable Ledger'] == 'Suspense Account'
            ]
        files = {
            "Clean_Bank.xlsx": st.session_state.cleaned_bank,
            "Mapped_Ledgers.xlsx": st.session_state.ledger_map,
            "Suspense_Ledger.xlsx": susp_df,
            "Reconciliation.xlsx": st.session_state.recon,
            "Sales_Vouchers.xlsx": st.session_state.sv,
            "Receipt_Vouchers.xlsx": st.session_state.rv,
            "Bank_Vouchers.xlsx": st.session_state.bv
        }
        if st.session_state.adj_log is not None and not st.session_state.adj_log.empty:
            files["Invoice_Adjustments.xlsx"] = st.session_state.adj_log

        for name, df in files.items():
            if df is not None and not df.empty:
                st.download_button(
                    f"📥 {name}", 
                    df_to_bytes(df), 
                    name, 
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key=f"dl_excel_{name}"
                )

    with c2:
        st.write("#### Tally XML Files")
        if st.session_state.xml_sv:
            xmls = {
                "Sales_Vouchers.xml": st.session_state.xml_sv,
                "Receipt_Vouchers.xml": st.session_state.xml_rv,
                "Bank_Vouchers.xml": st.session_state.xml_bv
            }
            for name, xml_str in xmls.items():
                st.download_button(
                    f"📄 {name}", 
                    xml_str, 
                    name, 
                    "application/xml",
                    key=f"dl_xml_{name}"
                )

            zip_buf = io.BytesIO()
            with zipfile.ZipFile(zip_buf, "w") as zf:
                for name, xml_str in xmls.items():
                    zf.writestr(name, xml_str)
            st.download_button(
                "📦 Download All XMLs (ZIP)", 
                zip_buf.getvalue(), 
                "All_Tally_XMLs.zip", 
                "application/zip", 
                type="primary",
                key="dl_xml_zip"
            )
