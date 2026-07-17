"""
Bank Statement → Tally Voucher & XML Generator (7-Step Workflow)
File: app.py | Run: streamlit run app.py
Requires: pip install streamlit pandas openpyxl numpy rapidfuzz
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
# CONSTANTS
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


# Keywords that identify CONTRA transactions (cash <-> bank movements)
CONTRA_KEYWORDS = ['CASH DEPOSIT', 'CASH DEP', 'CASH WDL', 'CASH WITHDRAWAL', 'ATM WDL',
                   'ATM CASH', 'BY SELF', '- SELF', 'SELF ', 'CHQ DEP', 'CDM ']
# Ledger names that are cash/bank nature => their bank entries are CONTRA
CASHBANK_LEDGER_HINTS = ['CASH', 'BANK', 'PETTY']

DEFAULT_LEDGERS = {
    'sales': 'Sales A/c',
    'cash': 'Cash',
    'cash_customer': 'Cash Customer',
    'bank': 'Main Bank A/c',
}

# ==========================================
# PAGE CONFIG & STYLE
# ==========================================
st.set_page_config(page_title="Bank → Tally XML Generator", page_icon="🏦",
                   layout="wide", initial_sidebar_state="expanded")
st.markdown("""
    <style>
    .main-header { font-size: 2rem; font-weight: 700; color: #1E3A8A; }
    .step-title { font-size: 1.35rem; font-weight: 600; color: #047857;
                  border-bottom: 2px solid #34D399; padding-bottom: 5px; margin: 10px 0 15px 0; }
    .helpbox { background:#EFF6FF; border-left:4px solid #3B82F6; padding:10px 14px;
               border-radius:4px; margin-bottom:14px; font-size:0.95rem; }
    </style>
""", unsafe_allow_html=True)

# ==========================================
# SESSION STATE
# ==========================================
def init_session():
    defaults = {
        'current_step': 1,
        'step_status': {i: (i == 1) for i in range(1, 8)},
        'known_ledgers': ['Suspense Account'],
        'audit_log': [],
        'company_name': 'My Company',
        'bank_profile': 'Auto-Detect',
        'ledger_names': dict(DEFAULT_LEDGERS),
    }
    for k, v in defaults.items():
        if k not in st.session_state:
            st.session_state[k] = v
    data_keys = ['raw_bank', 'cleaned_bank', 'ledger_map', 'base_ledger_map',
                 'cleaned_sales', 'recon', 'adj_sales', 'adj_log', 'adj_unres',
                 'sv', 'rv', 'bank_vouchers',
                 'xml_sales', 'xml_receipt', 'xml_bank', 'xml_masters']
    for k in data_keys:
        if k not in st.session_state:
            st.session_state[k] = None

def log_audit(action: str):
    st.session_state.audit_log.append(f"[{datetime.now().strftime('%H:%M:%S')}] {action}")

def reset_state_from(step: int):
    """Clear downstream data when an earlier step's input changes."""
    for i in range(step + 1, 8):
        st.session_state.step_status[i] = False
    if step <= 1:
        st.session_state.cleaned_bank = None
    if step <= 2:
        st.session_state.ledger_map = None
        st.session_state.base_ledger_map = None
        st.session_state.bank_vouchers = None
    if step <= 3:
        st.session_state.cleaned_sales = None
    if step <= 4:
        st.session_state.recon = None
        st.session_state.adj_sales = None
        st.session_state.adj_log = None
        st.session_state.adj_unres = None
    if step <= 6:
        st.session_state.sv = None
        st.session_state.rv = None
    st.session_state.xml_sales = None
    st.session_state.xml_receipt = None
    st.session_state.xml_bank = None
    st.session_state.xml_masters = None

def unlock_step(n: int):
    st.session_state.step_status[n] = True
    st.session_state.current_step = n
    st.rerun()

def reset_from_1(): reset_state_from(1)
def reset_from_2(): reset_state_from(2)
def reset_from_3(): reset_state_from(3)

init_session()

# ==========================================
# CORE HELPERS (verified logic)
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
    """Safely parse dates handling native datetimes, string formats, and Excel serial integers."""
    # Case 1: column is already datetime (Excel files with real date cells) — use directly.
    if pd.api.types.is_datetime64_any_dtype(date_series):
        return pd.to_datetime(date_series, errors='coerce')

    res = pd.Series(index=date_series.index, dtype='datetime64[ns]')

    # Guard mixed object columns: datetime/Timestamp values must never enter the
    # numeric (Excel-serial) path — pd.to_numeric turns them into epoch nanoseconds,
    # which overflows when interpreted as days.
    dt_mask = date_series.apply(lambda v: isinstance(v, (pd.Timestamp, datetime)))
    if dt_mask.any():
        res[dt_mask] = pd.to_datetime(date_series[dt_mask], errors='coerce', format='mixed')
        date_series = date_series.where(~dt_mask)

    numeric_mask = pd.to_numeric(date_series, errors='coerce').notna()
    if numeric_mask.any():
        dates = pd.to_datetime('1899-12-30') + pd.to_timedelta(pd.to_numeric(date_series[numeric_mask]), unit='D')
        min_date = pd.Timestamp('2000-01-01')
        max_date = pd.Timestamp.now() + pd.Timedelta(days=365)
        dates = dates.where((dates >= min_date) & (dates <= max_date), pd.NaT)
        res[numeric_mask] = dates

    str_mask = (~numeric_mask) & (~dt_mask)
    if str_mask.any():
        res[str_mask] = pd.to_datetime(date_series[str_mask], dayfirst=True, errors='coerce', format='mixed')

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


# ==========================================
# VOUCHER TYPE AUTO-DETECTION (Contra / Receipt / Payment)
# ==========================================
def detect_voucher_type(row) -> str:
    """Auto-detect Tally voucher type for a bank statement row.
    CONTRA  : cash deposits/withdrawals, transfers to own cash/bank ledgers
    RECEIPT : money coming IN  (Credit) from parties
    PAYMENT : money going OUT (Debit) to parties/expenses"""
    narration = str(row.get('Narration', '')).upper()
    ledger = str(row.get('Editable Ledger', '')).upper()

    if any(kw in narration for kw in CONTRA_KEYWORDS):
        return 'Contra'
    if any(h in ledger for h in CASHBANK_LEDGER_HINTS) and 'SUSPENSE' not in ledger:
        return 'Contra'
    return 'Receipt' if row.get('Credit', 0) > 0 else 'Payment'

def build_bank_vouchers(ledger_df: pd.DataFrame) -> pd.DataFrame:
    """Create the Tally-import format: Voucher No | Date | Voucher Type |
    Narration | Ledger Name | Debit | Credit."""
    bv = ledger_df.copy()
    bv['Voucher Type'] = bv.apply(detect_voucher_type, axis=1)
    bv['Voucher No'] = ['BNK-' + str(i + 1) for i in range(len(bv))]
    bv = bv.rename(columns={'Editable Ledger': 'Ledger Name'})
    return bv[['Voucher No', 'Date', 'Voucher Type', 'Narration', 'Ledger Name',
               'Debit', 'Credit', 'DateObj']]

# ==========================================
# TALLY XML GENERATION (one TALLYMESSAGE per voucher)
# ==========================================
def _xml_envelope(company_name: str):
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
    return envelope, reqdata

def _add_ledger_entry(voucher, ledger: str, amount: float, is_debit: bool):
    e = ET.SubElement(voucher, "ALLLEDGERENTRIES.LIST")
    ET.SubElement(e, "LEDGERNAME").text = xml_safe(ledger)
    ET.SubElement(e, "ISDEEMEDPOSITIVE").text = "Yes" if is_debit else "No"
    ET.SubElement(e, "AMOUNT").text = f"-{amount:.2f}" if is_debit else f"{amount:.2f}"

def _new_voucher(reqdata, vtype: str, date_obj, vch_no: str, narration: str):
    tallymsg = ET.SubElement(reqdata, "TALLYMESSAGE", {"xmlns:UDF": "TallyUDF"})
    voucher = ET.SubElement(tallymsg, "VOUCHER", {"VCHTYPE": vtype, "ACTION": "Create"})
    d = date_obj.strftime('%Y%m%d') if pd.notna(date_obj) else ""
    ET.SubElement(voucher, "DATE").text = d
    ET.SubElement(voucher, "EFFECTIVEDATE").text = d
    ET.SubElement(voucher, "VOUCHERTYPENAME").text = vtype
    ET.SubElement(voucher, "VOUCHERNUMBER").text = xml_safe(vch_no)
    ET.SubElement(voucher, "NARRATION").text = xml_safe(narration)
    return voucher

def _serialize(envelope) -> str:
    buf = io.BytesIO()
    ET.ElementTree(envelope).write(buf, encoding='utf-8', xml_declaration=True)
    xml_str = buf.getvalue().decode('utf-8')
    ET.fromstring(xml_str.encode('utf-8'))  # structural validation
    return xml_str

def generate_sales_xml(sv: pd.DataFrame, company: str, L: dict) -> str:
    envelope, reqdata = _xml_envelope(company)
    for _, r in sv.iterrows():
        v = _new_voucher(reqdata, 'Sales', r['DateObj'], r['Voucher No'], r['Narration'])
        party = str(r.get('Customer', L['cash_customer']))
        amt = float(r['Invoice Amount'])
        ET.SubElement(v, "PARTYLEDGERNAME").text = xml_safe(party)
        _add_ledger_entry(v, party, amt, is_debit=True)      # party Dr
        _add_ledger_entry(v, L['sales'], amt, is_debit=False)  # sales Cr
    return _serialize(envelope)

def generate_receipt_xml(rv: pd.DataFrame, company: str, L: dict) -> str:
    envelope, reqdata = _xml_envelope(company)
    for _, r in rv.iterrows():
        v = _new_voucher(reqdata, 'Receipt', r['DateObj'], r['Voucher No'], r['Narration'])
        amt = float(r['Amount'])
        ET.SubElement(v, "PARTYLEDGERNAME").text = xml_safe(L['cash'])
        _add_ledger_entry(v, L['cash'], amt, is_debit=True)             # cash Dr
        _add_ledger_entry(v, L['cash_customer'], amt, is_debit=False)   # customer Cr
    return _serialize(envelope)

def generate_bank_xml(bv: pd.DataFrame, company: str, L: dict) -> str:
    """Bank statement vouchers: Receipt (Cr), Payment (Dr), Contra (cash<->bank)."""
    envelope, reqdata = _xml_envelope(company)
    for _, r in bv.iterrows():
        vtype = r['Voucher Type']
        v = _new_voucher(reqdata, vtype, r['DateObj'], r['Voucher No'], r['Narration'])
        party = str(r['Ledger Name'])
        bank = L['bank']
        credit, debit = float(r['Credit']), float(r['Debit'])

        if vtype == 'Contra':
            # Money INTO bank (e.g. cash deposit): Bank Dr, Cash Cr
            # Money OUT of bank (e.g. cash withdrawal): Cash Dr, Bank Cr
            cash_side = party if any(h in party.upper() for h in CASHBANK_LEDGER_HINTS) else L['cash']
            if credit > 0:
                ET.SubElement(v, "PARTYLEDGERNAME").text = xml_safe(bank)
                _add_ledger_entry(v, bank, credit, is_debit=True)
                _add_ledger_entry(v, cash_side, credit, is_debit=False)
            else:
                ET.SubElement(v, "PARTYLEDGERNAME").text = xml_safe(cash_side)
                _add_ledger_entry(v, cash_side, debit, is_debit=True)
                _add_ledger_entry(v, bank, debit, is_debit=False)
        elif vtype == 'Receipt':
            ET.SubElement(v, "PARTYLEDGERNAME").text = xml_safe(bank)
            _add_ledger_entry(v, bank, credit, is_debit=True)
            _add_ledger_entry(v, party, credit, is_debit=False)
        else:  # Payment
            ET.SubElement(v, "PARTYLEDGERNAME").text = xml_safe(party)
            _add_ledger_entry(v, party, debit, is_debit=True)
            _add_ledger_entry(v, bank, debit, is_debit=False)
    return _serialize(envelope)

def generate_ledger_masters_xml(ledger_names: List[str], company: str) -> str:
    """Create missing ledger masters so import never fails on unknown ledger."""
    envelope = ET.Element("ENVELOPE")
    header = ET.SubElement(envelope, "HEADER")
    ET.SubElement(header, "TALLYREQUEST").text = "Import Data"
    body = ET.SubElement(envelope, "BODY")
    importdata = ET.SubElement(body, "IMPORTDATA")
    reqdesc = ET.SubElement(importdata, "REQUESTDESC")
    ET.SubElement(reqdesc, "REPORTNAME").text = "All Masters"
    sv_node = ET.SubElement(reqdesc, "STATICVARIABLES")
    ET.SubElement(sv_node, "SVCURRENTCOMPANY").text = xml_safe(company)
    reqdata = ET.SubElement(importdata, "REQUESTDATA")

    def parent_for(name: str) -> str:
        u = name.upper()
        if 'CASH' in u: return 'Cash-in-Hand'
        if 'BANK' in u: return 'Bank Accounts'
        if 'SALES' in u: return 'Sales Accounts'
        if 'SUSPENSE' in u: return 'Suspense A/c'
        return 'Sundry Debtors'

    for name in sorted(set(ledger_names)):
        if not name:
            continue
        msg = ET.SubElement(reqdata, "TALLYMESSAGE", {"xmlns:UDF": "TallyUDF"})
        ledger = ET.SubElement(msg, "LEDGER", {"NAME": xml_safe(name), "ACTION": "Create"})
        ET.SubElement(ledger, "NAME").text = xml_safe(name)
        ET.SubElement(ledger, "PARENT").text = parent_for(name)
        ET.SubElement(ledger, "OPENINGBALANCE").text = "0"
    return _serialize(envelope)

# ==========================================
# SHARED UI: table with search & filters
# ==========================================
def render_table_with_filters(df: pd.DataFrame, key_prefix: str = ""):
    if df is None or df.empty:
        st.info("No data available to display.")
        return
    kp = key_prefix or f"s{st.session_state.current_step}"
    filtered_df = df.copy()
    with st.expander("🔍 Search & Filters", expanded=False):
        query = st.text_input("Keyword search", key=f"q_{kp}")
        fc1, fc2, fc3 = st.columns(3)
        if 'DateObj' in filtered_df.columns and filtered_df['DateObj'].notna().any():
            dmin, dmax = filtered_df['DateObj'].min().date(), filtered_df['DateObj'].max().date()
            with fc1:
                dr = st.date_input("Date range", value=(dmin, dmax), min_value=dmin,
                                   max_value=dmax, key=f"dr_{kp}")
            if isinstance(dr, (list, tuple)) and len(dr) == 2:
                filtered_df = filtered_df[(filtered_df['DateObj'].dt.date >= dr[0]) &
                                          (filtered_df['DateObj'].dt.date <= dr[1])]
        amt_col = next((c for c in ['Amount', 'Invoice Amount', 'Credit', 'Debit']
                        if c in filtered_df.columns), None)
        if amt_col:
            vals = pd.to_numeric(filtered_df[amt_col], errors='coerce').fillna(0)
            lo, hi = float(vals.min()), float(vals.max())
            if hi > lo:
                with fc2:
                    ar = st.slider(f"{amt_col} range", lo, hi, (lo, hi), key=f"ar_{kp}")
                filtered_df = filtered_df[(vals >= ar[0]) & (vals <= ar[1])]
        with fc3:
            for cat in ['Ledger Name', 'Editable Ledger', 'Voucher Type', 'Customer']:
                if cat in filtered_df.columns:
                    opts = sorted(filtered_df[cat].dropna().astype(str).unique().tolist())
                    if 1 < len(opts) <= 200:
                        sel = st.multiselect(cat, opts, key=f"cat_{cat}_{kp}")
                        if sel:
                            filtered_df = filtered_df[filtered_df[cat].astype(str).isin(sel)]
    if query:
        mask = filtered_df.astype(str).apply(
            lambda x: x.str.contains(query, case=False, na=False, regex=False)).any(axis=1)
        filtered_df = filtered_df[mask]
    st.caption(f"Showing {len(filtered_df)} of {len(df)} rows")
    st.dataframe(filtered_df.drop(columns=['DateObj'], errors='ignore'), use_container_width=True)

# ==========================================
# HEADER, DASHBOARD, SIDEBAR
# ==========================================
st.markdown('<div class="main-header">🏦 Bank Statement → Tally XML Generator</div>',
            unsafe_allow_html=True)

with st.expander("📊 Summary Dashboard", expanded=False):
    c1, c2, c3, c4, c5 = st.columns(5)
    cb = st.session_state.cleaned_bank
    c1.metric("Bank Debit", f"₹ {cb['Debit'].sum():,.0f}" if cb is not None else "-")
    c2.metric("Bank Credit", f"₹ {cb['Credit'].sum():,.0f}" if cb is not None else "-")
    cs = st.session_state.cleaned_sales
    c3.metric("Book Sales", f"₹ {cs['Invoice Amount'].sum():,.0f}" if cs is not None else "-")
    rec = st.session_state.recon
    c4.metric("Cash Sales", f"₹ {rec.loc[rec['Difference'] > 0, 'Difference'].sum():,.0f}"
              if rec is not None else "-")
    lmap = st.session_state.ledger_map
    c5.metric("Suspense", int((lmap['Editable Ledger'] == 'Suspense Account').sum())
              if lmap is not None else "-")

with st.expander("📜 Audit Log", expanded=False):
    for entry in reversed(st.session_state.audit_log):
        st.text(entry)
    if not st.session_state.audit_log:
        st.write("No actions yet.")

st.progress(st.session_state.current_step / 7.0)

st.sidebar.title("Workflow (7 Steps)")
STEP_NAMES = ["1. Upload Bank Statement", "2. Ledger Mapping (Tally Format)",
              "3. Upload Book Entries", "4. Reconciliation & Date Adjustment",
              "5. Sales Vouchers", "6. Cash Receipt Vouchers", "7. Generate Tally XML"]
for i, name in enumerate(STEP_NAMES, 1):
    if st.sidebar.button(name, disabled=not st.session_state.step_status[i],
                         use_container_width=True,
                         type="primary" if st.session_state.current_step == i else "secondary"):
        st.session_state.current_step = i
        st.rerun()

st.sidebar.markdown("---")
st.sidebar.subheader("⚙️ Tally Settings")
st.session_state.company_name = st.sidebar.text_input("Tally Company Name",
                                                      st.session_state.company_name)
L = st.session_state.ledger_names
L['sales'] = st.sidebar.text_input("Sales Ledger", L['sales'])
L['cash'] = st.sidebar.text_input("Cash Ledger", L['cash'])
L['cash_customer'] = st.sidebar.text_input("Cash Customer Ledger", L['cash_customer'])
L['bank'] = st.sidebar.text_input("Bank Ledger", L['bank'])

step = st.session_state.current_step

# ==========================================
# STEP 1 — UPLOAD & CLEAN BANK STATEMENT
# ==========================================
if step == 1:
    st.markdown('<div class="step-title">Step 1: Upload Bank Statement</div>', unsafe_allow_html=True)
    st.markdown('<div class="helpbox">Upload your bank statement Excel or CSV. '
                'The app automatically finds the header row, detects columns (Date, Narration, '
                'Debit/Credit), removes duplicates & total rows, and cleans the data.</div>',
                unsafe_allow_html=True)

    profile = st.selectbox("Bank Format", list(BANK_PROFILES.keys()),
                           help="Choose your bank for exact matching, or leave Auto-Detect.")
    st.session_state.bank_profile = profile

    file = st.file_uploader("Bank Statement (.xlsx / .xls / .csv)",
                            type=['xlsx', 'xls', 'csv'], on_change=reset_from_1)
    if file:
        try:
            df, header_row = read_bank_file(file, BANK_PROFILES[profile])
            st.session_state.raw_bank = df
            col_map = detect_columns(df, BANK_PROFILES[profile])
            cleaned = clean_bank_statement(df, col_map)
            st.success(f"✅ Statement read: header found at row {header_row}, "
                       f"{len(cleaned)} clean transactions.")
            m1, m2, m3 = st.columns(3)
            m1.metric("Transactions", len(cleaned))
            m2.metric("Total Credit (In)", f"₹ {cleaned['Credit'].sum():,.0f}")
            m3.metric("Total Debit (Out)", f"₹ {cleaned['Debit'].sum():,.0f}")
            render_table_with_filters(cleaned, "step1")
            if st.button("✅ Confirm & Go to Ledger Mapping", type="primary"):
                st.session_state.cleaned_bank = cleaned
                log_audit(f"Bank statement loaded: {len(cleaned)} rows.")
                unlock_step(2)
        except Exception as e:
            st.error(f"Could not process file: {e}")

# ==========================================
# STEP 2 — LEDGER MAPPING (TALLY FORMAT)
# ==========================================
elif step == 2:
    st.markdown('<div class="step-title">Step 2: Ledger Mapping — Tally Import Format</div>',
                unsafe_allow_html=True)
    st.markdown('<div class="helpbox">Optionally upload old accounting data (columns: '
                '<b>Narration</b>, <b>Ledger Name</b>) so the app learns your ledgers. '
                'Unmatched entries become <b>Suspense Account</b> — clear them using bulk rules '
                'or the searchable dropdown below. Voucher Type (Receipt / Payment / <b>Contra</b>) '
                'is detected automatically.</div>', unsafe_allow_html=True)

    with st.expander("📚 Learn from Previous Data (optional)",
                     expanded=st.session_state.ledger_map is None):
        file = st.file_uploader("Previous data (Narration + Ledger Name)",
                                type=['xlsx', 'xls', 'csv'], on_change=reset_from_2)
        col1, col2, col3 = st.columns(3)
        if file:
            try:
                mdf = pd.read_csv(file) if file.name.endswith('.csv') else pd.read_excel(file)
                if 'Narration' not in mdf.columns or 'Ledger Name' not in mdf.columns:
                    st.error("File must have columns: 'Narration' and 'Ledger Name'")
                else:
                    with col1:
                        if st.button("🤖 Run Auto Mapping"):
                            for l in mdf['Ledger Name'].dropna().unique():
                                if l not in st.session_state.known_ledgers:
                                    st.session_state.known_ledgers.append(l)
                            mapped = map_ledgers(st.session_state.cleaned_bank, mdf)
                            st.session_state.base_ledger_map = mapped.copy()
                            st.session_state.ledger_map = mapped
                            st.rerun()
            except Exception as e:
                st.error(f"Mapping failed: {e}")
        with col2:
            if st.session_state.ledger_map is None:
                if st.button("⏭️ Skip — Start Fresh (all Suspense)"):
                    fresh = st.session_state.cleaned_bank.copy()
                    fresh['Suggested Ledger'] = 'Suspense Account'
                    fresh['Editable Ledger'] = 'Suspense Account'
                    st.session_state.base_ledger_map = fresh.copy()
                    st.session_state.ledger_map = fresh
                    log_audit("Ledger mapping started fresh.")
                    st.rerun()
        with col3:
            if st.session_state.base_ledger_map is not None:
                if st.button("↩️ Reset Edits"):
                    st.session_state.ledger_map = st.session_state.base_ledger_map.copy()
                    st.rerun()

    if st.session_state.ledger_map is not None:
        lm = st.session_state.ledger_map

        st.write("### ⚡ Bulk Assign (map many rows in one click)")
        b1, b2, b3, b4 = st.columns([3, 2, 3, 2])
        with b1:
            kw = st.text_input("Narration contains", key="bulk_kw",
                               placeholder="e.g. UPI SETTLEMENT")
        with b2:
            side = st.selectbox("Side", ["Any", "Credit only", "Debit only"], key="bulk_side")
        with b3:
            choice = st.selectbox("Ledger", ["« Type new ledger »"] +
                                  sorted(st.session_state.known_ledgers), key="bulk_sel")
            target = (st.text_input("New ledger name", key="bulk_new").strip()
                      if choice == "« Type new ledger »" else choice)
        with b4:
            only_susp = st.checkbox("Only unmapped", value=True, key="bulk_susp")

        if kw:
            mask = lm['Narration'].astype(str).str.contains(kw, case=False, na=False, regex=False)
            if side == "Credit only": mask &= lm['Credit'] > 0
            elif side == "Debit only": mask &= lm['Debit'] > 0
            if only_susp: mask &= lm['Editable Ledger'] == 'Suspense Account'
            n = int(mask.sum())
            st.info(f"**{n}** matching row(s)")
            if n and target and st.button(f"✅ Apply '{target}' to {n} rows", type="primary"):
                lm.loc[mask, 'Editable Ledger'] = target
                if target not in st.session_state.known_ledgers:
                    st.session_state.known_ledgers.append(target)
                log_audit(f"Bulk-assigned '{target}' to {n} rows ('{kw}').")
                st.rerun()

        st.write("### ✏️ Review & Edit (searchable dropdown — type to search)")
        mode = st.radio("Edit mode", ["Dropdown (search existing)", "Free text (type anything)"],
                        horizontal=True, key="edit_mode")
        only_view = st.checkbox("Show only Suspense rows", key="only_susp_view")

        if mode.startswith("Dropdown"):
            cfg = st.column_config.SelectboxColumn("Ledger Name",
                    options=sorted(st.session_state.known_ledgers), required=True)
        else:
            cfg = st.column_config.TextColumn("Ledger Name", required=True)

        view = lm if not only_view else lm[lm['Editable Ledger'] == 'Suspense Account']
        edited = st.data_editor(view.drop(columns=['DateObj']),
                                column_config={"Editable Ledger": cfg},
                                disabled=["Date", "Narration", "RefNo", "Debit", "Credit",
                                          "Suggested Ledger"],
                                use_container_width=True,
                                key=f"editor_{mode[:4]}_{only_view}")
        lm.loc[edited.index, 'Editable Ledger'] = (edited['Editable Ledger'].astype(str)
                                                   .str.strip().replace('', 'Suspense Account'))
        for l in lm['Editable Ledger'].dropna().unique():
            if l and l not in st.session_state.known_ledgers:
                st.session_state.known_ledgers.append(l)

        total, susp = len(lm), int((lm['Editable Ledger'] == 'Suspense Account').sum())
        p1, p2, p3 = st.columns(3)
        p1.metric("Mapped", total - susp)
        p2.metric("Suspense", susp)
        p3.metric("Done", f"{(total - susp) / total * 100:.0f}%")
        st.progress((total - susp) / total if total else 0.0)

        st.write("### 🧾 Tally Import Format Preview")
        st.caption("Voucher No | Date | Voucher Type (auto: Receipt / Payment / Contra) | "
                   "Narration | Ledger Name | Debit | Credit")
        bv_preview = build_bank_vouchers(lm)
        vt_counts = bv_preview['Voucher Type'].value_counts()
        v1, v2, v3 = st.columns(3)
        v1.metric("Receipt", int(vt_counts.get('Receipt', 0)))
        v2.metric("Payment", int(vt_counts.get('Payment', 0)))
        v3.metric("Contra", int(vt_counts.get('Contra', 0)))
        st.dataframe(bv_preview.drop(columns=['DateObj']).head(15), use_container_width=True)

        if st.button("✅ Confirm Mapping & Go to Book Entries", type="primary"):
            st.session_state.bank_vouchers = bv_preview
            log_audit(f"Ledger mapping locked: {total - susp}/{total} mapped.")
            unlock_step(3)

# ==========================================
# STEP 3 — UPLOAD BOOK ENTRIES
# ==========================================
elif step == 3:
    st.markdown('<div class="step-title">Step 3: Upload Book Entries (Sales Register)</div>',
                unsafe_allow_html=True)
    st.markdown('<div class="helpbox">Upload your sales book Excel with columns: '
                '<b>Date</b>, <b>Invoice Number</b> (unique bill no), <b>Invoice Amount</b>. '
                'Optional: Customer Name, GST Number.</div>', unsafe_allow_html=True)

    file = st.file_uploader("Book Entries (.xlsx / .xls / .csv)",
                            type=['xlsx', 'xls', 'csv'], on_change=reset_from_3)
    if file:
        try:
            sdf = pd.read_csv(file) if file.name.endswith('.csv') else pd.read_excel(file)
            cleaned_sdf, warnings = validate_sales_data(sdf)
            if warnings:
                st.warning("Validation notes:")
                st.table(pd.DataFrame(warnings))
            if cleaned_sdf is not None:
                m1, m2 = st.columns(2)
                m1.metric("Invoices", len(cleaned_sdf))
                m2.metric("Total Book Sales", f"₹ {cleaned_sdf['Invoice Amount'].sum():,.0f}")
                render_table_with_filters(cleaned_sdf, "step3")
                if st.button("✅ Go to Reconciliation", type="primary"):
                    st.session_state.cleaned_sales = cleaned_sdf
                    log_audit(f"Book entries loaded: {len(cleaned_sdf)} invoices.")
                    unlock_step(4)
            else:
                st.error("Cannot proceed — fix the fatal errors above.")
        except Exception as e:
            st.error(f"Could not read file: {e}")

# ==========================================
# STEP 4 — RECONCILIATION & INVOICE DATE ADJUSTMENT
# ==========================================
elif step == 4:
    st.markdown('<div class="step-title">Step 4: Day-wise Reconciliation & '
                'Invoice Date Adjustment</div>', unsafe_allow_html=True)
    st.markdown('<div class="helpbox"><b>Difference = Book Sales − Bank Collection.</b> '
                'Positive = cash sales ✅. Negative = mismatch ❌ (UPI settles next day, so '
                'yesterday\'s sale reaches bank today). The adjuster moves invoice dates only '
                '±1 day — invoice number and amount NEVER change — until no day is negative.</div>',
                unsafe_allow_html=True)

    bank_src = st.session_state.ledger_map
    recon = generate_reconciliation(st.session_state.adj_sales
                                    if st.session_state.adj_sales is not None
                                    else st.session_state.cleaned_sales, bank_src)
    st.session_state.recon = recon

    st.bar_chart(recon.set_index('Date')[['Book Sales', 'Bank Collection']])

    def hl(v):
        if v < -FLOAT_TOLERANCE: return 'background-color:#FECACA'
        if v > FLOAT_TOLERANCE: return 'background-color:#A7F3D0'
        return ''
    st.dataframe(recon.drop(columns=['DateObj']).style.map(hl, subset=['Difference']),
                 use_container_width=True)

    has_neg = (recon['Difference'] < -FLOAT_TOLERANCE).any()
    if not has_neg:
        st.success("✅ No negative days — reconciliation is clean.")
        if st.session_state.adj_sales is None:
            st.session_state.adj_sales = st.session_state.cleaned_sales.copy()
            st.session_state.adj_log = pd.DataFrame()
            st.session_state.adj_unres = pd.DataFrame()
    else:
        st.warning("❌ Negative days found — run the date adjuster.")
        if st.button("🔧 Auto-Adjust Invoice Dates (UPI T+1)", type="primary"):
            with st.spinner("Adjusting..."):
                adj, log, unres = smart_invoice_adjustment(st.session_state.cleaned_sales, bank_src)
                st.session_state.adj_sales, st.session_state.adj_log, st.session_state.adj_unres = adj, log, unres
                st.session_state.recon = generate_reconciliation(adj, bank_src)
            st.rerun()

    if st.session_state.adj_log is not None and not st.session_state.adj_log.empty:
        with st.expander("📋 Adjusted Invoices (old date → new date)", expanded=True):
            st.dataframe(st.session_state.adj_log, use_container_width=True)
    if st.session_state.adj_unres is not None and not st.session_state.adj_unres.empty:
        st.error("Some days cannot be fixed within ±1 day — check these manually:")
        st.dataframe(st.session_state.adj_unres, use_container_width=True)

    if st.session_state.adj_sales is not None:
        if st.button("✅ Go to Sales Vouchers", type="primary"):
            unlock_step(5)

# ==========================================
# STEP 5 — SALES VOUCHERS (using adjusted dates)
# ==========================================
elif step == 5:
    st.markdown('<div class="step-title">Step 5: Sales Vouchers</div>', unsafe_allow_html=True)
    st.markdown('<div class="helpbox">One Sales voucher per invoice, using the '
                '<b>adjusted invoice dates</b> from Step 4.</div>', unsafe_allow_html=True)

    sv = st.session_state.adj_sales.copy()
    sv = sv.sort_values('DateObj')
    sv['Voucher Type'] = 'Sales'
    sv['Voucher No'] = ['SLS-' + str(i + 1) for i in range(len(sv))]
    sv['Customer'] = sv['Customer Name'] if 'Customer Name' in sv.columns else L['cash_customer']
    sv['Customer'] = sv['Customer'].fillna(L['cash_customer'])
    sv['Sales Ledger'] = L['sales']
    sv['Narration'] = "Being goods sold vide Bill No " + sv['Invoice Number'].astype(str)
    st.session_state.sv = sv

    m1, m2 = st.columns(2)
    m1.metric("Sales Vouchers", len(sv))
    m2.metric("Total", f"₹ {sv['Invoice Amount'].sum():,.0f}")
    render_table_with_filters(sv[['Voucher No', 'Voucher Type', 'Date', 'Invoice Number',
                                  'Customer', 'Sales Ledger', 'Invoice Amount', 'Narration',
                                  'DateObj']], "step5")
    if st.button("✅ Go to Cash Receipt Vouchers", type="primary"):
        log_audit(f"Created {len(sv)} sales vouchers.")
        unlock_step(6)

# ==========================================
# STEP 6 — CASH RECEIPT VOUCHERS
# ==========================================
elif step == 6:
    st.markdown('<div class="step-title">Step 6: Cash Receipt Vouchers</div>', unsafe_allow_html=True)
    st.markdown('<div class="helpbox">For each day where Book Sales &gt; Bank Collection, the '
                'difference was received in <b>cash</b>. Example: book ₹56,000, bank ₹50,000 → '
                'Cash Receipt ₹6,000.</div>', unsafe_allow_html=True)

    recon = generate_reconciliation(st.session_state.adj_sales, st.session_state.ledger_map)
    st.session_state.recon = recon
    rv = recon[recon['Difference'] > FLOAT_TOLERANCE].copy()
    rv['Voucher Type'] = 'Receipt'
    rv['Voucher No'] = ['RCPT-' + str(i + 1) for i in range(len(rv))]
    rv['Cash Ledger'] = L['cash']
    rv['Customer Ledger'] = L['cash_customer']
    rv['Amount'] = rv['Difference'].round(2)
    rv['Narration'] = "Being cash sales received for " + rv['Date']
    st.session_state.rv = rv

    m1, m2 = st.columns(2)
    m1.metric("Receipt Vouchers", len(rv))
    m2.metric("Total Cash Received", f"₹ {rv['Amount'].sum():,.0f}")
    render_table_with_filters(rv[['Voucher No', 'Voucher Type', 'Date', 'Cash Ledger',
                                  'Customer Ledger', 'Amount', 'Narration', 'DateObj']], "step6")
    if st.button("✅ Go to XML Generation", type="primary"):
        log_audit(f"Created {len(rv)} cash receipt vouchers.")
        unlock_step(7)

# ==========================================
# STEP 7 — GENERATE & DOWNLOAD TALLY XML
# ==========================================
elif step == 7:
    st.markdown('<div class="step-title">Step 7: Generate Tally XML & Download</div>',
                unsafe_allow_html=True)
    st.markdown('<div class="helpbox">Three voucher XMLs are created — <b>Sales</b>, '
                '<b>Cash Receipt</b>, and <b>Bank</b> (Receipt / Payment / Contra auto-detected) — '
                'plus an optional <b>Ledger Masters</b> XML that creates any missing ledgers. '
                'Import the Masters file FIRST in Tally, then the vouchers. '
                '(Tally: Gateway → Import Data → Vouchers/Masters)</div>', unsafe_allow_html=True)

    include_masters = st.checkbox("Also create Ledger Masters XML (recommended — import first)",
                                  value=True)

    if st.button(f"⚙️ Generate XML for '{st.session_state.company_name}'", type="primary"):
        try:
            with st.spinner("Building XML..."):
                comp = st.session_state.company_name
                st.session_state.xml_sales = generate_sales_xml(st.session_state.sv, comp, L)
                st.session_state.xml_receipt = generate_receipt_xml(st.session_state.rv, comp, L)
                bv = build_bank_vouchers(st.session_state.ledger_map)
                st.session_state.bank_vouchers = bv
                st.session_state.xml_bank = generate_bank_xml(bv, comp, L)
                if include_masters:
                    all_ledgers = (set(bv['Ledger Name'].astype(str)) |
                                   set(st.session_state.sv['Customer'].astype(str)) |
                                   {L['sales'], L['cash'], L['cash_customer'], L['bank'],
                                    'Suspense Account'})
                    st.session_state.xml_masters = generate_ledger_masters_xml(sorted(all_ledgers), comp)
                log_audit("All XML files generated and validated.")
            st.success("✅ All XML files generated and structurally validated!")
        except Exception as e:
            st.error(f"XML generation failed: {e}")

    if st.session_state.xml_sales:
        st.write("### 📥 Downloads")
        d1, d2 = st.columns(2)
        with d1:
            st.write("**Tally XML Files** (import into Tally Prime)")
            xmls = {}
            if st.session_state.xml_masters:
                xmls["1_Ledger_Masters.xml"] = st.session_state.xml_masters
            xmls["2_Bank_Vouchers.xml"] = st.session_state.xml_bank
            xmls["3_Sales_Vouchers.xml"] = st.session_state.xml_sales
            xmls["4_Cash_Receipt_Vouchers.xml"] = st.session_state.xml_receipt
            for name, xs in xmls.items():
                st.download_button(f"📄 {name}", xs, name, "application/xml",
                                   key=f"dl_{name}")
            zip_buf = io.BytesIO()
            with zipfile.ZipFile(zip_buf, "w") as zf:
                for name, xs in xmls.items():
                    zf.writestr(name, xs)
            st.download_button("📦 All XMLs (ZIP)", zip_buf.getvalue(),
                               "Tally_Import_Files.zip", "application/zip", type="primary")
        with d2:
            st.write("**Excel Reports**")
            def to_xlsx(df):
                out = io.BytesIO()
                with pd.ExcelWriter(out, engine='openpyxl') as w:
                    df.drop(columns=['DateObj'], errors='ignore').to_excel(w, index=False)
                return out.getvalue()
            reports = {
                "Clean_Bank_Statement.xlsx": st.session_state.cleaned_bank,
                "Bank_Vouchers_TallyFormat.xlsx": st.session_state.bank_vouchers,
                "Reconciliation.xlsx": st.session_state.recon,
                "Invoice_Date_Adjustments.xlsx": st.session_state.adj_log,
                "Sales_Vouchers.xlsx": st.session_state.sv,
                "Cash_Receipt_Vouchers.xlsx": st.session_state.rv,
            }
            for name, df in reports.items():
                if df is not None and not df.empty:
                    st.download_button(f"📥 {name}", to_xlsx(df), name,
                        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        key=f"dlx_{name}")
